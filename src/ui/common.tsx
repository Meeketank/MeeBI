import React, { useEffect, useId, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { useFocusTrap, menuKeys, focusFirstItem } from './shell/a11y';
import { createPortal } from 'react-dom';
import { X, ChevronDown, ChevronRight, ChevronLeft, Check, AlertTriangle, GripHorizontal } from 'lucide-react';

export const cx = (...c: (string | false | null | undefined)[]) => c.filter(Boolean).join(' ');

// ── Buttons ────────────────────────────────────────────────────────────────

type BtnVariant = 'primary' | 'secondary' | 'ghost' | 'danger' | 'subtle';

export function Btn({ variant = 'secondary', size = 'md', className, children, ...rest }: React.ButtonHTMLAttributes<HTMLButtonElement> & { variant?: BtnVariant; size?: 'sm' | 'md' }) {
  const base = 'inline-flex items-center justify-center gap-1.5 rounded-md font-medium transition-colors disabled:opacity-40 disabled:pointer-events-none focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500/50 whitespace-nowrap';
  const sizes = { sm: 'h-7 px-2 text-xs', md: 'h-8 px-3 text-sm' };
  const variants: Record<BtnVariant, string> = {
    primary: 'bg-blue-600 text-white hover:bg-blue-700 shadow-[inset_0_1px_0_rgba(255,255,255,.18),0_1px_2px_rgba(37,99,235,.35)]',
    secondary: 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-50 shadow-sm',
    ghost: 'text-slate-700 hover:bg-slate-100',
    subtle: 'bg-slate-100 text-slate-700 hover:bg-slate-200',
    danger: 'bg-red-600 text-white hover:bg-red-700 shadow-sm',
  };
  return <button type="button" className={cx(base, sizes[size], variants[variant], className)} {...rest}>{children}</button>;
}

export function IconBtn({ active, className, children, label, ...rest }: React.ButtonHTMLAttributes<HTMLButtonElement> & { active?: boolean; label: string }) {
  return (
    <button
      type="button"
      title={label}
      aria-label={label}
      aria-pressed={active}
      className={cx('inline-flex items-center justify-center h-7 min-w-7 px-1 rounded text-slate-700 hover:bg-slate-200/70 disabled:opacity-35 disabled:pointer-events-none transition-colors', active && 'bg-blue-100 text-blue-700 hover:bg-blue-100', className)}
      {...rest}
    >
      {children}
    </button>
  );
}

// ── Inputs ───────────────────────────────────────────────────────────────

export const inputCls = 'h-8 w-full rounded-md border border-slate-300 bg-white px-2 text-sm text-slate-800 placeholder:text-slate-400 focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/20';

export function TextInput(props: React.InputHTMLAttributes<HTMLInputElement>) {
  return <input {...props} className={cx(inputCls, props.className)} />;
}

export function TextArea(props: React.TextareaHTMLAttributes<HTMLTextAreaElement>) {
  return <textarea {...props} className={cx(inputCls, 'h-auto resize-y py-1.5', props.className)} />;
}

export function Select({ value, onChange, options, className, placeholder, ...rest }: { value: string; onChange: (v: string) => void; options: { value: string; label: string; disabled?: boolean }[]; className?: string; placeholder?: string } & Omit<React.SelectHTMLAttributes<HTMLSelectElement>, 'onChange' | 'value'>) {
  return (
    <select aria-label={placeholder?.replace(/…$/, '')} value={value} onChange={e => onChange(e.target.value)} className={cx(inputCls, 'pr-7', className)} {...rest}>
      {placeholder !== undefined && <option value="">{placeholder}</option>}
      {options.map(o => <option key={o.value} value={o.value} disabled={o.disabled}>{o.label}</option>)}
    </select>
  );
}

export function Field({ label, children, hint, group }: { label: string; children: ReactNode; hint?: ReactNode; group?: boolean }) {
  // group: several controls under one caption (a <label> must wrap a single control)
  const Tag = group ? 'div' : 'label';
  return (
    <Tag className="block" role={group ? 'group' : undefined} aria-label={group ? label : undefined}>
      <span className="mb-1 block text-xs font-medium text-slate-600">{label}</span>
      {children}
      {hint && <span className="mt-1 block text-[11px] text-slate-500">{hint}</span>}
    </Tag>
  );
}

export function Checkbox({ checked, onChange, label, className }: { checked: boolean; onChange: (b: boolean) => void; label: ReactNode; className?: string }) {
  return (
    <label className={cx('mr-3 inline-flex items-center gap-2 text-sm text-slate-700 cursor-pointer select-none', className)}>
      <input type="checkbox" checked={checked} onChange={e => onChange(e.target.checked)} className="h-3.5 w-3.5 rounded border-slate-300 accent-blue-600" />
      {label}
    </label>
  );
}

// ── Popover & menus ──────────────────────────────────────────────────────

// Open floating layers (menus, submenus, pickers), oldest first. A click inside a
// newer layer (e.g. a submenu) does not close the older ones.
const layers: { el: HTMLElement; seq: number }[] = [];
let layerSeq = 0;
let lastOutside: { target: Node; t: number } | null = null;

/** True when a press on `el` just closed a popover — its click should not reopen it (toggle buttons). */
export const closedJustNowBy = (el: Element) => !!lastOutside && performance.now() - lastOutside.t < 500 && el.contains(lastOutside.target);

/**
 * Calls `onOut` for a pointer press outside `ref` (and outside any layer opened
 * after it), or for Escape when this is the topmost layer. Listens in the capture
 * phase, so it also works over areas that stop event propagation (grid, charts).
 * Presses inside `ignore` (e.g. the button that toggles the menu) are left to it.
 */
export function useOutside(ref: React.RefObject<HTMLElement>, onOut: () => void, enabled = true, ignore?: React.RefObject<HTMLElement>) {
  const cb = useRef(onOut);
  cb.current = onOut;
  useEffect(() => {
    if (!enabled) return;
    const seq = ++layerSeq;
    const entry = { el: ref.current as HTMLElement, seq };
    if (entry.el) layers.push(entry);
    const inside = (t: Node) =>
      !!ref.current?.contains(t) || !!ignore?.current?.contains(t) || layers.some(l => l.seq > seq && l.el.contains(t));
    const down = (e: Event) => { if (!inside(e.target as Node)) { lastOutside = { target: e.target as Node, t: performance.now() }; cb.current(); } };
    const key = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return;
      const top = layers[layers.length - 1];
      if (!top || top === entry) { e.stopPropagation(); cb.current(); }
    };
    // scrolling somewhere else, resizing or leaving the window also closes (like Office menus)
    const wheel = (e: Event) => { if (!inside(e.target as Node)) cb.current(); };
    const away = () => cb.current();
    document.addEventListener('pointerdown', down, true);
    document.addEventListener('keydown', key, true);
    document.addEventListener('wheel', wheel, { capture: true, passive: true });
    window.addEventListener('blur', away);
    window.addEventListener('resize', away);
    return () => {
      document.removeEventListener('pointerdown', down, true);
      document.removeEventListener('keydown', key, true);
      document.removeEventListener('wheel', wheel, true);
      window.removeEventListener('blur', away);
      window.removeEventListener('resize', away);
      const i = layers.indexOf(entry);
      if (i >= 0) layers.splice(i, 1);
    };
  }, [ref, enabled, ignore]);
}

/**
 * Stops React events inside a portal from bubbling up the component tree.
 * React forwards events from a portal to its React parents even though the
 * portal is drawn elsewhere, so without this a click in a dialog opened from
 * the grid (chart editor, filter menu…) would also reach the grid and select
 * the cell underneath, steal focus from inputs, or start a drag.
 */
const stop = (e: React.SyntheticEvent) => e.stopPropagation();
export const portalShield = {
  onMouseDown: stop, onMouseUp: stop, onClick: stop, onDoubleClick: stop, onContextMenu: stop,
  onPointerDown: stop, onPointerUp: stop, onPointerMove: stop,
  onTouchStart: stop, onTouchMove: stop, onTouchEnd: stop,
  onKeyDown: stop, onKeyUp: stop, onWheel: stop, onDragStart: stop, onDrop: stop,
} as const;

export interface AnchorRect { left: number; top: number; bottom: number; right: number }

export function Popover({ anchor, onClose, children, className, align = 'start', placement = 'below', ignore, onMouseEnter, onMouseLeave }: {
  anchor: AnchorRect; onClose: () => void; children: ReactNode; className?: string; align?: 'start' | 'end'; placement?: 'below' | 'right';
  ignore?: React.RefObject<HTMLElement>; onMouseEnter?: () => void; onMouseLeave?: () => void;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState<{ left: number; top: number; up: boolean } | null>(null);
  useOutside(ref, onClose, true, ignore);
  useLayoutEffect(() => {
    const el = ref.current; if (!el) return;
    const w = el.offsetWidth, h = el.offsetHeight;
    let left = placement === 'right' ? anchor.right : align === 'end' ? anchor.right - w : anchor.left;
    let top = placement === 'right' ? anchor.top : anchor.bottom + 4;
    let up = false;
    if (left + w > window.innerWidth - 8) left = placement === 'right' ? anchor.left - w : window.innerWidth - w - 8;
    if (left < 8) left = 8;
    if (top + h > window.innerHeight - 8) { top = Math.max(8, placement === 'right' ? window.innerHeight - h - 8 : anchor.top - h - 4); up = placement !== 'right'; }
    setPos({ left, top, up });
  }, [anchor.left, anchor.top, anchor.right, anchor.bottom, align, placement]);
  return createPortal(
    <div ref={ref} data-layer="" {...portalShield} onMouseEnter={onMouseEnter} onMouseLeave={onMouseLeave}
      style={{ left: pos?.left ?? anchor.left, top: pos?.top ?? anchor.bottom, visibility: pos ? 'visible' : 'hidden', maxHeight: 'calc(100dvh - 16px)', maxWidth: 'calc(100vw - 16px)', overflowY: 'auto', transformOrigin: placement === 'right' ? 'left top' : pos?.up ? 'left bottom' : 'left top' }}
      className={cx('fixed z-[1000] rounded-xl border border-slate-200/80 bg-white/95 shadow-xl shadow-slate-900/10 ring-1 ring-black/[.02] backdrop-blur-md', pos && 'anim-pop', className)}>
      {children}
    </div>,
    document.body,
  );
}

export type MenuItem =
  | { divider: true }
  | { header: string }
  | { label: string; icon?: ReactNode; shortcut?: string; onClick?: () => void; disabled?: boolean; checked?: boolean; danger?: boolean; submenu?: MenuItem[]; title?: string };

export function MenuList({ items, onClose, inline, onBack }: { items: MenuItem[]; onClose: () => void; inline?: boolean; onBack?: () => void }) {
  const [sub, setSub] = useState<{ idx: number; rect: AnchorRect; el?: HTMLElement } | null>(null);
  const [openIdx, setOpenIdx] = useState<number | null>(null);
  const timer = useRef<number>(0);
  const keep = () => clearTimeout(timer.current);
  const leave = () => { clearTimeout(timer.current); timer.current = window.setTimeout(() => setSub(null), 280); };
  useEffect(() => () => clearTimeout(timer.current), []);
  // phones: big rows, and a submenu opens in place under its item instead of beside the menu
  if (inline) {
    return (
      <div className="py-1 text-[15px]" role="menu">
        {items.map((it, i) => {
          if ('divider' in it) return <div key={i} className="my-1 border-t border-slate-100" />;
          if ('header' in it) return <div key={i} className="px-4 pb-1 pt-2 text-[11px] font-semibold uppercase tracking-wide text-slate-400">{it.header}</div>;
          const open = !!it.submenu && openIdx === i;
          return (
            <div key={i}>
              <button type="button" role="menuitem" disabled={it.disabled} title={it.title} aria-expanded={it.submenu ? open : undefined}
                onClick={() => { if (it.submenu) { setOpenIdx(open ? null : i); return; } it.onClick?.(); onClose(); }}
                className={cx('flex min-h-[44px] w-full items-center gap-3 px-4 py-2 text-left active:bg-slate-100 disabled:opacity-40', open && 'bg-slate-50', it.danger ? 'text-red-600' : 'text-slate-800')}>
                <span className="flex w-5 shrink-0 justify-center text-slate-500">{it.checked ? <Check className="h-4 w-4 text-blue-600" /> : it.icon}</span>
                <span className="flex-1">{it.label}</span>
                {it.submenu && <ChevronDown className={cx('h-4 w-4 text-slate-400 transition-transform', open && 'rotate-180')} />}
              </button>
              {open && <div className="ml-8 border-l border-slate-200"><MenuList items={it.submenu!} onClose={onClose} inline /></div>}
            </div>
          );
        })}
      </div>
    );
  }
  return (
    <div className="min-w-[200px] py-1 text-sm" role="menu" ref={focusFirstItem} onMouseLeave={leave} onMouseEnter={keep}
      onKeyDown={e => {
        // Left in a submenu goes back to the item that opened it
        if (e.key === 'ArrowLeft' && onBack) { e.preventDefault(); e.stopPropagation(); onBack(); return; }
        menuKeys(e);
      }}>
      {items.map((it, i) => {
        if ('divider' in it) return <div key={i} className="my-1 border-t border-slate-100" />;
        if ('header' in it) return <div key={i} className="px-3 pt-2 pb-1 text-[11px] font-semibold uppercase tracking-wide text-slate-400">{it.header}</div>;
        const open = !!it.submenu && sub?.idx === i;
        return (
          <button key={i} type="button" role="menuitem" disabled={it.disabled} title={it.title} aria-haspopup={it.submenu ? 'menu' : undefined} aria-expanded={it.submenu ? open : undefined}
            onMouseEnter={e => { keep(); if (it.submenu) { const r = e.currentTarget.getBoundingClientRect(); setSub({ idx: i, rect: r }); } else setSub(null); }}
            onClick={e => { if (it.submenu) { const r = e.currentTarget.getBoundingClientRect(); setSub(open ? null : { idx: i, rect: r }); return; } it.onClick?.(); onClose(); }}
            onKeyDown={e => { if (it.submenu && e.key === 'ArrowRight') { e.preventDefault(); const r = e.currentTarget.getBoundingClientRect(); setSub({ idx: i, rect: r, el: e.currentTarget }); } }}
            className={cx('flex w-full items-center gap-2.5 px-3 py-1.5 text-left transition-colors duration-100 hover:bg-slate-100 disabled:opacity-40 disabled:hover:bg-transparent', open && 'bg-slate-100', it.danger ? 'text-red-600' : 'text-slate-700')}>
            <span className="flex min-w-4 shrink-0 justify-center text-slate-500">{it.checked ? <Check className="h-3.5 w-3.5 text-blue-600" /> : it.icon}</span>
            <span className="flex-1">{it.label}</span>
            {it.shortcut && <span className="text-xs text-slate-400">{it.shortcut}</span>}
            {it.submenu && <ChevronRight className="h-3.5 w-3.5 text-slate-400" />}
            {open && (
              <Popover anchor={sub!.rect} placement="right" onClose={() => setSub(null)} onMouseEnter={keep} onMouseLeave={leave}>
                <MenuList items={it.submenu!} onClose={onClose} onBack={() => { const el = sub?.el; setSub(null); el?.focus(); }} />
              </Popover>
            )}
          </button>
        );
      })}
    </div>
  );
}

export function Menu({ trigger, items, align = 'start', className }: { trigger: (open: boolean) => ReactNode; items: MenuItem[] | (() => MenuItem[]); align?: 'start' | 'end'; className?: string }) {
  const [rect, setRect] = useState<AnchorRect | null>(null);
  const btn = useRef<HTMLSpanElement>(null);
  return (
    <span ref={btn} className={cx('relative inline-flex', className)} onClick={e => {
      // clicks inside the open menu (portal) bubble here through React — ignore them
      if (rect && !(e.currentTarget as HTMLElement).contains(e.target as Node)) return;
      const r = (e.currentTarget as HTMLElement).getBoundingClientRect(); setRect(rect ? null : r);
    }}>
      {trigger(!!rect)}
      {rect && (
        <Popover anchor={rect} align={align} ignore={btn} onClose={() => setRect(null)}>
          <MenuList items={typeof items === 'function' ? items() : items} onClose={() => setRect(null)} />
        </Popover>
      )}
    </span>
  );
}

export function MenuTrigger({ label, icon, open, className, compact }: { label?: string; icon?: ReactNode; open: boolean; className?: string; compact?: boolean }) {
  return (
    <span role="button" tabIndex={0} aria-haspopup="menu" aria-expanded={open} aria-label={label}
      onKeyDown={e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); (e.currentTarget as HTMLElement).click(); } }}
      className={cx('inline-flex h-7 cursor-pointer items-center gap-1 rounded px-1.5 text-xs text-slate-700 hover:bg-slate-200/70 focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500/50', open && 'bg-slate-200', className)} title={label}>
      {icon}{label && !compact && <span>{label}</span>}<ChevronDown className="h-3 w-3 text-slate-500" />
    </span>
  );
}

/** Context menu at a screen position. */
export function ContextMenu({ x, y, items, onClose }: { x: number; y: number; items: MenuItem[]; onClose: () => void }) {
  const phone = useIsMobile();
  if (phone) return <BottomSheet onClose={onClose}><MenuList items={items} onClose={onClose} inline /></BottomSheet>;
  return (
    <Popover anchor={{ left: x, right: x, top: y, bottom: y }} onClose={onClose}>
      <MenuList items={items} onClose={onClose} />
    </Popover>
  );
}

/** Phones: a menu or panel that slides up from the bottom, over a dimmed screen; swipe it down, or tap outside, to close. */
export function BottomSheet({ onClose, children }: { onClose: () => void; children: ReactNode }) {
  const panel = useRef<HTMLDivElement>(null);
  const shade = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopPropagation(); onClose(); } };
    document.addEventListener('keydown', k, true);
    return () => document.removeEventListener('keydown', k, true);
  }, [onClose]);
  useSwipeDown(panel, panel, onClose, shade);
  useKeyboardAware(shade);
  return createPortal(
    <div ref={shade} data-layer="" {...portalShield} className="fixed inset-0 z-[1000] flex flex-col justify-end bg-slate-900/30" onClick={e => { if (e.target === e.currentTarget) onClose(); }}>
      <div ref={panel} className="anim-pop max-h-[min(80dvh,calc(var(--vvh,100dvh)-24px))] overflow-y-auto overscroll-none rounded-t-2xl bg-white pb-[max(12px,env(safe-area-inset-bottom))] shadow-2xl" style={{ touchAction: 'pan-y' }}>
        <div data-swipe-handle="" className="sticky top-0 z-[1] flex cursor-grab justify-center bg-white pb-2 pt-2.5"><span className="h-1.5 w-10 rounded-full bg-slate-300" /></div>
        {children}
      </div>
    </div>,
    document.body,
  );
}

/**
 * Phones and tablets: keep a full-screen layer (a dialog's backdrop, a bottom sheet) on the part of the screen
 * the on-screen keyboard leaves visible, moving with the keyboard as it opens and closes. Without it the layer
 * stayed sized to the whole screen, so its bottom (and the box being typed in) sat behind the keyboard while
 * the browser shifted the page around under it. Sets `--vvh` to the visible height for the content's max height.
 */
export function useKeyboardAware(layer: React.RefObject<HTMLElement>) {
  useLayoutEffect(() => {
    const vv = typeof window !== 'undefined' ? window.visualViewport : null;
    const el = layer.current;
    if (!vv || !el) return;
    let raf = 0;
    const fit = () => {
      raf = 0;
      el.style.top = `${vv.offsetTop}px`;
      el.style.bottom = 'auto';
      el.style.height = `${vv.height}px`;
      el.style.setProperty('--vvh', `${vv.height}px`);
      // the keyboard is up: the box being typed in stays in sight inside the dialog
      if (window.innerHeight - vv.height > 120) {
        const a = document.activeElement as HTMLElement | null;
        if (a && el.contains(a) && a.matches('input, textarea, select, [contenteditable]')) a.scrollIntoView({ block: 'nearest' });
      }
    };
    const later = () => { if (!raf) raf = requestAnimationFrame(fit); };
    fit();
    vv.addEventListener('resize', later);
    vv.addEventListener('scroll', later);
    return () => { cancelAnimationFrame(raf); vv.removeEventListener('resize', later); vv.removeEventListener('scroll', later); };
  }, [layer]);
}

/**
 * Phones: a finger pulling a sheet down from its top closes it, like the system sheets. The sheet follows the
 * finger, and lets go past a quarter of its height (or on a quick flick) to slide away; short of that it springs
 * back. While the sheet's own list is scrolled down, the finger scrolls the list instead, unless it started on the
 * grab handle. `scroller` is the box that scrolls (often the sheet itself); `shade` fades with the pull.
 */
export function useSwipeDown(
  sheet: React.RefObject<HTMLElement>,
  scroller: React.RefObject<HTMLElement>,
  onClose: () => void,
  shade?: React.RefObject<HTMLElement>,
) {
  const close = useRef(onClose);
  close.current = onClose;
  useEffect(() => {
    const el = sheet.current;
    if (!el) return;
    let start: { y: number; x: number; t: number; handle: boolean } | null = null;
    let pulling = false, dy = 0, lastY = 0, lastT = 0, speed = 0;
    const place = (y: number, animate: boolean) => {
      el.style.transition = animate ? 'transform .22s cubic-bezier(.2,.8,.2,1)' : 'none';
      el.style.transform = y ? `translateY(${y}px)` : '';
      const sh = shade?.current;
      // the dim behind the sheet lightens as it is pulled away (its colour only, so the sheet itself stays solid)
      if (sh) { sh.style.transition = animate ? 'background-color .22s' : 'none'; sh.style.backgroundColor = y ? `rgba(15,23,42,${(0.3 * Math.max(0, 1 - y / Math.max(1, el.offsetHeight))).toFixed(3)})` : ''; }
    };
    const down = (e: TouchEvent) => {
      if (e.touches.length !== 1) { start = null; return; }
      const t = e.touches[0];
      const handle = !!(e.target as HTMLElement).closest?.('[data-swipe-handle]');
      start = { y: t.clientY, x: t.clientX, t: performance.now(), handle };
      pulling = false; dy = 0; lastY = t.clientY; lastT = start.t; speed = 0;
    };
    const move = (e: TouchEvent) => {
      if (!start || e.touches.length !== 1) return;
      const t = e.touches[0];
      const d = t.clientY - start.y;
      if (!pulling) {
        const atTop = (scroller.current?.scrollTop ?? 0) <= 0;
        // a pull starts on a downward move from the handle, or from anywhere once the list is at its top
        if (d > 6 && d > Math.abs(t.clientX - start.x) && (start.handle || atTop)) { pulling = true; start.y = t.clientY; }
        else if (Math.abs(d) > 6 || Math.abs(t.clientX - start.x) > 6) { start = null; return; } // a scroll of the list
        else return;
      }
      e.preventDefault(); // the page and the list stay still while the sheet follows the finger
      const now = performance.now();
      if (now > lastT) speed = (t.clientY - lastY) / (now - lastT);
      lastY = t.clientY; lastT = now;
      dy = Math.max(0, t.clientY - start.y);
      place(dy, false);
    };
    const up = () => {
      if (!start) return;
      start = null;
      if (!pulling) return;
      pulling = false;
      if (dy > Math.min(140, el.offsetHeight * 0.25) || (speed > 0.6 && dy > 20)) {
        place(el.offsetHeight + 40, true);
        window.setTimeout(() => close.current(), 200);
      } else place(0, true);
    };
    el.addEventListener('touchstart', down, { passive: true });
    el.addEventListener('touchmove', move, { passive: false });
    el.addEventListener('touchend', up);
    el.addEventListener('touchcancel', up);
    return () => {
      el.removeEventListener('touchstart', down);
      el.removeEventListener('touchmove', move);
      el.removeEventListener('touchend', up);
      el.removeEventListener('touchcancel', up);
    };
  }, [sheet, scroller, shade]);
}

// ── Modal ─────────────────────────────────────────────────────────────────

export function Modal({ title, onClose, children, footer, width = 480 }: { title: ReactNode; onClose: () => void; children: ReactNode; footer?: ReactNode; width?: number }) {
  const [offset, setOffset] = useState<{ x: number; y: number }>({ x: 0, y: 0 });
  const [isDragging, setIsDragging] = useState(false);
  const dragStart = useRef<{ mouseX: number; mouseY: number; startX: number; startY: number } | null>(null);

  useEffect(() => {
    // an open menu inside the dialog takes Escape first
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape' && !layers.length) { e.stopPropagation(); onClose(); } };
    document.addEventListener('keydown', k, true);
    return () => document.removeEventListener('keydown', k, true);
  }, [onClose]);

  const handleHeaderMouseDown = (e: React.MouseEvent) => {
    // Only drag on primary left-click (button 0)
    if (e.button !== 0) return;
    // Don't drag if clicking buttons, inputs, links, or controls inside header
    if ((e.target as HTMLElement).closest('button, input, a, select, [data-nodrag]')) return;
    e.preventDefault();
    setIsDragging(true);
    dragStart.current = {
      mouseX: e.clientX,
      mouseY: e.clientY,
      startX: offset.x,
      startY: offset.y,
    };

    const handleMouseMove = (moveEv: MouseEvent) => {
      // the left button is no longer the only one held (released, or another pressed): the drag is over
      if (moveEv.buttons !== 1) {
        handleMouseUp();
        return;
      }
      if (!dragStart.current) return;
      const dx = moveEv.clientX - dragStart.current.mouseX;
      const dy = moveEv.clientY - dragStart.current.mouseY;
      // Clamp within viewport
      const halfW = (window.innerWidth - (width || 480)) / 2;
      const maxDeltaX = Math.max(0, halfW + 100);
      const maxDeltaY = Math.max(0, (window.innerHeight - 300) / 2);
      const clampedX = Math.max(-maxDeltaX, Math.min(maxDeltaX, dragStart.current.startX + dx));
      const clampedY = Math.max(-maxDeltaY, Math.min(maxDeltaY, dragStart.current.startY + dy));
      setOffset({ x: clampedX, y: clampedY });
    };

    // pressing or releasing any other button (the right one) ends the drag where it is, and no menu opens over it
    const handleOtherButton = (ev: MouseEvent) => { if (ev.button !== 0) { ev.preventDefault(); handleMouseUp(); } };
    const handleContextMenu = (ev: MouseEvent) => { ev.preventDefault(); handleMouseUp(); };

    const handleMouseUp = () => {
      setIsDragging(false);
      dragStart.current = null;
      window.removeEventListener('mousemove', handleMouseMove, true);
      window.removeEventListener('mouseup', handleMouseUp, true);
      window.removeEventListener('pointerup', handleMouseUp, true);
      window.removeEventListener('pointercancel', handleMouseUp, true);
      window.removeEventListener('mousedown', handleOtherButton, true);
      window.removeEventListener('contextmenu', handleContextMenu, true);
      window.removeEventListener('blur', handleMouseUp);
      document.removeEventListener('visibilitychange', handleMouseUp);
    };

    // capture phase: the dialog stops its own mouse events from bubbling (portalShield), which used to hide the
    // release from these listeners, so the dialog kept following the pointer after the button was let go
    window.addEventListener('mousemove', handleMouseMove, true);
    window.addEventListener('mouseup', handleMouseUp, true);
    window.addEventListener('pointerup', handleMouseUp, true);
    window.addEventListener('pointercancel', handleMouseUp, true);
    window.addEventListener('mousedown', handleOtherButton, true);
    window.addEventListener('contextmenu', handleContextMenu, true);
    window.addEventListener('blur', handleMouseUp);
    document.addEventListener('visibilitychange', handleMouseUp);
  };

  const box = useRef<HTMLDivElement>(null);
  const layer = useRef<HTMLDivElement>(null);
  useFocusTrap(box);
  useKeyboardAware(layer);
  const titleId = useId();

  return createPortal(
    <div
      ref={layer}
      className="anim-fade fixed inset-0 z-[900] flex items-end justify-center bg-slate-950/40 backdrop-blur-[2px] sm:items-center sm:p-4"
      {...portalShield}
      onMouseDown={e => {
        e.stopPropagation();
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        ref={box}
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        className={cx(
          'mb-dialog anim-rise flex max-h-[min(92dvh,calc(var(--vvh,100dvh)-8px))] w-full flex-col rounded-t-2xl bg-white shadow-2xl shadow-slate-900/25 sm:max-h-[90vh] sm:rounded-2xl border border-slate-200/80 transition-shadow',
          isDragging && 'shadow-[0_25px_50px_-12px_rgba(0,0,0,0.35)] select-none'
        )}
        style={{
          maxWidth: width,
          transform: offset.x !== 0 || offset.y !== 0 ? `translate(${offset.x}px, ${offset.y}px)` : undefined,
          transition: isDragging ? 'none' : 'transform 0.15s ease-out',
        }}
      >
        {/* Draggable Header */}
        <div
          onMouseDown={handleHeaderMouseDown}
          onDoubleClick={() => setOffset({ x: 0, y: 0 })}
          title="Drag header to move dialog (double-click to reset)"
          className={cx(
            'relative flex items-center justify-between border-b border-slate-200 px-5 py-3 cursor-grab select-none active:cursor-grabbing bg-gradient-to-b from-slate-50 to-white sm:rounded-t-2xl',
            isDragging && 'cursor-grabbing bg-blue-50/50'
          )}
        >
          <div className="flex items-center gap-2 min-w-0 pr-2">
            <GripHorizontal aria-hidden className="h-4 w-4 text-slate-400 shrink-0 hover:text-slate-600 transition-colors" />
            <h2 id={titleId} className="text-base font-semibold text-slate-900 truncate">{title}</h2>
          </div>
          <div className="flex items-center gap-1 shrink-0" data-nodrag>
            {(offset.x !== 0 || offset.y !== 0) && (
              <button
                type="button"
                onClick={() => setOffset({ x: 0, y: 0 })}
                className="rounded px-1.5 py-0.5 text-[11px] font-medium text-slate-500 hover:bg-slate-200 hover:text-slate-800 transition-colors"
                title="Reset dialog to center"
              >
                Reset position
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="rounded p-2 text-slate-400 sm:p-1 hover:bg-slate-100 hover:text-slate-700 transition-colors"
              aria-label="Close"
              title="Close (Esc)"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>
        <div className="overflow-auto px-4 py-4 sm:px-5 bg-white text-slate-900">{children}</div>
        {footer && (
          <div className="flex flex-wrap justify-end gap-2 border-t border-slate-200 bg-slate-50/60 px-5 py-3 pb-[max(0.75rem,env(safe-area-inset-bottom))] sm:rounded-b-2xl">
            {footer}
          </div>
        )}
      </div>
    </div>,
    document.body,
  );
}

// ── Colours ───────────────────────────────────────────────────────────────

export const PALETTE = [
  '#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#cccccc', '#d9d9d9', '#efefef', '#f3f3f3', '#ffffff',
  '#980000', '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff', '#4a86e8', '#0000ff', '#9900ff', '#ff00ff',
  '#e6b8af', '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#c9daf8', '#cfe2f3', '#d9d2e9', '#ead1dc',
  '#dd7e6b', '#ea9999', '#f9cb9c', '#ffe599', '#b6d7a8', '#a2c4c9', '#a4c2f4', '#9fc5e8', '#b4a7d6', '#d5a6bd',
  '#a61c00', '#cc0000', '#e69138', '#f1c232', '#6aa84f', '#45818e', '#3c78d8', '#3d85c6', '#674ea7', '#a64d79',
  '#5b0f00', '#660000', '#783f04', '#7f6000', '#274e13', '#0c343d', '#1c4587', '#073763', '#20124d', '#4c1130',
];

export function ColorGrid({ onPick, noneLabel }: { onPick: (c: string | undefined) => void; noneLabel?: string }) {
  return (
    <div className="p-2">
      {noneLabel && <button type="button" className="mb-2 w-full rounded border border-slate-200 px-2 py-1 text-left text-xs hover:bg-slate-50" onClick={() => onPick(undefined)}>{noneLabel}</button>}
      <div className="grid grid-cols-10 gap-1">
        {PALETTE.map(c => <button type="button" key={c} title={c} onClick={() => onPick(c)} className="h-5 w-5 rounded-sm border border-slate-200 hover:scale-110 transition-transform" style={{ background: c }} />)}
      </div>
      <label className="mt-2 flex items-center gap-2 text-xs text-slate-600">Custom <input type="color" className="h-6 w-10 cursor-pointer" onChange={e => onPick(e.target.value)} /></label>
    </div>
  );
}

export function ColorButton({ icon, color, onPick, label, noneLabel }: { icon: ReactNode; color?: string; onPick: (c: string | undefined) => void; label: string; noneLabel: string }) {
  const [rect, setRect] = useState<AnchorRect | null>(null);
  const toggle = useRef<HTMLButtonElement>(null);
  return (
    <span className="inline-flex">
      <button type="button" title={label} className="flex h-7 flex-col items-center justify-center rounded-l px-1 hover:bg-slate-200/70" onClick={() => onPick(color)}>
        {icon}
        <span className="mt-px h-[3px] w-4 rounded-sm" style={{ background: color ?? 'transparent', outline: color ? undefined : '1px solid #cbd5e1' }} />
      </button>
      <button ref={toggle} type="button" title={`${label} options`} aria-haspopup="true" aria-expanded={!!rect} className="flex h-7 items-center rounded-r px-0.5 hover:bg-slate-200/70" onClick={e => setRect(rect ? null : e.currentTarget.getBoundingClientRect())}>
        <ChevronDown className="h-3 w-3 text-slate-500" />
      </button>
      {rect && <Popover anchor={rect} ignore={toggle} onClose={() => setRect(null)}><ColorGrid noneLabel={noneLabel} onPick={c => { onPick(c); setRect(null); }} /></Popover>}
    </span>
  );
}

export function EmptyState({ icon, title, children, action, className }: { icon: ReactNode; title: string; children?: ReactNode; action?: ReactNode; className?: string }) {
  return (
    <div className={cx("flex flex-col items-center justify-center py-16 text-center", className)}>
      <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-full bg-blue-50 text-blue-600">{icon}</div>
      <h3 className="text-base font-semibold text-slate-800">{title}</h3>
      {children && <div className="mt-1 max-w-md text-sm text-slate-500">{children}</div>}
      {action && <div className="mt-4">{action}</div>}
    </div>
  );
}

/** Inline editable text (double-click or click to edit). */
export function EditableText({ value, onChange, className, inputClassName }: { value: string; onChange: (v: string) => void; className?: string; inputClassName?: string }) {
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState(value);
  useEffect(() => setDraft(value), [value]);
  if (editing) {
    return (
      <input autoFocus value={draft} onChange={e => setDraft(e.target.value)} onFocus={e => e.target.select()}
        onBlur={() => { setEditing(false); if (draft.trim() && draft !== value) onChange(draft.trim()); else setDraft(value); }}
        onKeyDown={e => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur(); if (e.key === 'Escape') { setDraft(value); setEditing(false); } e.stopPropagation(); }}
        className={cx('rounded border border-blue-500 px-1 outline-none', inputClassName)} />
    );
  }
  return <span className={cx('cursor-text rounded px-1 hover:bg-slate-100', className)} onClick={() => setEditing(true)} title="Click to rename">{value}</span>;
}

// ── Responsive helpers ─────────────────────────────────────────────────────

// phones, and tablets held upright: side panes become drawers and reports use the stacked touch layout
const MOBILE_Q = '(max-width: 767px), (pointer: coarse) and (max-width: 1023px)';

export function useIsMobile(): boolean {
  const [m, setM] = useState(() => typeof matchMedia !== 'undefined' && matchMedia(MOBILE_Q).matches);
  useEffect(() => {
    const mq = matchMedia(MOBILE_Q);
    const h = () => setM(mq.matches);
    mq.addEventListener('change', h);
    return () => mq.removeEventListener('change', h);
  }, []);
  return m;
}

const TOUCH_Q = '(pointer: coarse), (max-width: 767px)';

/** Phones and tablets (a touch screen, or a narrow window): the sheet shows its touch toolbar. */
export function useTouchUi(): boolean {
  const [m, setM] = useState(() => typeof matchMedia !== 'undefined' && matchMedia(TOUCH_Q).matches);
  useEffect(() => {
    const mq = matchMedia(TOUCH_Q);
    const h = () => setM(mq.matches);
    mq.addEventListener('change', h);
    return () => mq.removeEventListener('change', h);
  }, []);
  return m;
}

/** A side panel on desktop; a slide-over drawer (shown while `open`) on phones. */
/** Whether a side pane was folded away last time (remembered in this browser only). */
function useFolded(key?: string): [boolean, (v: boolean) => void] {
  const [folded, setFolded] = useState(() => { if (!key) return false; try { return localStorage.getItem('meebi.fold.' + key) === '1'; } catch { return false; } });
  const set = (v: boolean) => {
    setFolded(v);
    if (key) try { localStorage.setItem('meebi.fold.' + key, v ? '1' : '0'); } catch { /* private window: just not remembered */ }
    // layouts that size themselves on window resize (the report canvas) pick up the new width
    requestAnimationFrame(() => window.dispatchEvent(new Event('resize')));
  };
  return [folded, set];
}

export const SidePaneContext = React.createContext<{ folded: boolean; setFolded: (v: boolean) => void; toggle: () => void } | null>(null);

export function SidePaneFoldButton({ className }: { className?: string }) {
  const ctx = React.useContext(SidePaneContext);
  if (!ctx) return null;
  return (
    <button
      type="button"
      onClick={ctx.toggle}
      title="Hide pane"
      aria-label="Hide pane"
      className={cx("inline-flex h-6 w-6 items-center justify-center rounded text-slate-400 hover:bg-slate-100 hover:text-slate-700 transition-colors focus:outline-none", className)}
    >
      <ChevronRight className="h-3.5 w-3.5" />
    </button>
  );
}

export function SidePane({ side, width, open, onClose, title, className, children, foldKey }: { side: 'left' | 'right'; width: number; open: boolean; onClose: () => void; title: string; className?: string; children: ReactNode; foldKey?: string }) {
  const mobile = useIsMobile();
  const effectiveKey = foldKey ?? `${side}-${title.toLowerCase().replace(/[^a-z0-9]/g, '-')}`;
  const [folded, setFolded] = useFolded(effectiveKey);

  if (!mobile) {
    const Out = side === 'right' ? ChevronLeft : ChevronRight;

    if (folded) {
      return (
        <aside
          role="region"
          aria-label={title}
          className={cx(
            'no-print relative flex shrink-0 flex-col items-center border-slate-200 bg-slate-50/90 text-slate-500 transition-colors',
            side === 'right' ? 'border-l' : 'border-r'
          )}
          style={{ width: 24 }}
        >
          <button
            type="button"
            onClick={() => setFolded(false)}
            aria-expanded={false}
            title={`Show ${title} (bring back)`}
            aria-label={`Show ${title}`}
            className="mt-2 flex h-5 w-5 items-center justify-center rounded text-slate-500 hover:bg-blue-100 hover:text-blue-700 transition-all focus:outline-none focus-visible:ring-1 focus-visible:ring-blue-500 cursor-pointer"
          >
            <Out className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => setFolded(false)}
            className="flex-1 w-full flex flex-col items-center pt-3 pb-2 cursor-pointer hover:bg-slate-100/70 text-slate-500 hover:text-slate-800 transition-colors"
            title={`Click to show ${title}`}
          >
            <span className="[writing-mode:vertical-rl] select-none text-[11px] font-medium tracking-wide">
              {title}
            </span>
          </button>
        </aside>
      );
    }

    return (
      <SidePaneContext.Provider value={{ folded, setFolded, toggle: () => setFolded(!folded) }}>
        <aside className={cx('no-print shrink-0 border-slate-200', side === 'left' ? 'border-r' : 'border-l', className)} style={{ width }}>
          {children}
        </aside>
      </SidePaneContext.Provider>
    );
  }
  if (!open) return null;
  return createPortal(
    <div className="fixed inset-0 z-[800] flex" {...portalShield} onMouseDown={e => { e.stopPropagation(); if (e.target === e.currentTarget) onClose(); }}>
      <div className="anim-fade pointer-events-none absolute inset-0 bg-slate-900/30" />
      <aside role="dialog" aria-label={title} className={cx('relative flex h-full flex-col bg-white shadow-2xl', side === 'right' ? 'anim-drawer-right ml-auto' : 'anim-drawer-left')} style={{ width: `min(88vw, ${Math.max(width, 300)}px)` }}>
        <div className="flex h-11 shrink-0 items-center justify-between border-b border-slate-200 px-3">
          <span className="text-sm font-semibold text-slate-800">{title}</span>
          <button type="button" onClick={onClose} className="rounded p-1.5 text-slate-500 hover:bg-slate-100" aria-label="Close panel"><X className="h-4 w-4" /></button>
        </div>
        <div className={cx('min-h-0 flex-1', className)}>{children}</div>
      </aside>
    </div>,
    document.body,
  );
}

/** A date (and time) as dd-mm-yyyy HH:MM, with two-digit days and months. */
export function dateStamp(at: number | string | Date, withTime = true): string {
  const d = new Date(at);
  const p = (n: number) => String(n).padStart(2, '0');
  const day = `${p(d.getDate())}-${p(d.getMonth() + 1)}-${d.getFullYear()}`;
  return withTime ? `${day} ${p(d.getHours())}:${p(d.getMinutes())}` : day;
}

/** Error boundary to prevent any single visual or query error from crashing the dashboard */
export class VisualErrorBoundary extends React.Component<
  { children: React.ReactNode; visualTitle?: string; onReset?: () => void },
  { error: Error | null }
> {
  override state: { error: Error | null } = { error: null };
  static getDerivedStateFromError(error: Error) {
    return { error };
  }
  override componentDidCatch(error: Error, info: React.ErrorInfo) {
    console.error('Visual error caught by boundary:', error, info);
  }
  override render() {
    if (this.state.error) {
      return (
        <div className="flex h-full flex-col items-center justify-center p-3 text-center">
          <div className="mb-1.5 rounded-full bg-amber-50 p-2 text-amber-600">
            <AlertTriangle className="h-5 w-5" />
          </div>
          <div className="text-xs font-semibold text-slate-800">
            {this.props.visualTitle ? `Unable to display ${this.props.visualTitle}` : 'Unable to display visual'}
          </div>
          <p className="mt-1 max-w-[240px] text-[11px] text-slate-500">
            {this.state.error.message || 'The data dropped or query could not be computed for this visual.'}
          </p>
          <button
            type="button"
            className="mt-2.5 rounded border border-slate-300 bg-white px-2 py-0.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            onClick={() => {
              this.setState({ error: null });
              this.props.onReset?.();
            }}
          >
            Retry
          </button>
        </div>
      );
    }
    return this.props.children;
  }
}
