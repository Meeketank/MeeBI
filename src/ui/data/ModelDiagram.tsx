// The model diagram: every table as a card with its columns and types. Drag a
// card by its title to move it; drag a column onto a column of another table
// to relate them. Lines show cardinality (1 and *), solid for active and
// dashed for inactive, with arrows for the direction filters flow.

import { useEffect, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent as ReactKeyboardEvent } from 'react';
import { ArrowLeftRight, CalendarDays, ChevronDown, ChevronUp, Key, Link2, Pencil, Trash2, Unlink, ZoomIn, ZoomOut, Maximize2, Lock, Move } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Relationship, RelCardinality, Table } from '../../engine/types';
import { keyOf, type Model } from '../../engine/model';
import { typeIcon } from '../fields';
import { Btn, Checkbox, ContextMenu, Field, Select, cx, type MenuItem } from '../common';

const W = 220, HEAD = 32, ROW = 22, SHOW = 10, GAP_X = 120, GAP_Y = 28;
const MIN_ZOOM = 0.25, MAX_ZOOM = 2;

export function uniqueness(model: Model, tid: string, col: string) {
  const c = model.column(tid, col);
  if (!c) return { unique: false, values: new Set<string>(), count: 0 };
  const seen = new Set<string>();
  let dup = false, count = 0;
  for (const v of c.ds.cols[c.idx]) {
    if (v === null || v === '') continue;
    count++;
    const k = keyOf(v, 'text').key;
    if (seen.has(k)) dup = true;
    seen.add(k);
  }
  return { unique: !dup, values: seen, count };
}

export const CARD_LABEL: Record<RelCardinality, string> = { manyToOne: 'Many to one (* : 1)', oneToOne: 'One to one (1 : 1)', manyToMany: 'Many to many (* : *)' };
const ends = (c: RelCardinality | undefined) => (c === 'oneToOne' ? ['1', '1'] : c === 'manyToMany' ? ['*', '*'] : ['*', '1']);

/** How well the many side's keys find a row on the one side: the check Power BI does when a relationship is made. */
export function keyMatch(model: Model, rel: Pick<Relationship, 'fromTable' | 'fromColumn' | 'toTable' | 'toColumn'>) {
  const from = model.column(rel.fromTable, rel.fromColumn), to = uniqueness(model, rel.toTable, rel.toColumn);
  let rows = 0, blank = 0, missing = 0;
  const examples: string[] = [];
  if (from) for (const v of from.ds.cols[from.idx]) {
    rows++;
    if (v === null || v === '') { blank++; continue; }
    const k = keyOf(v, 'text').key;
    if (!to.values.has(k)) { missing++; if (examples.length < 3 && !examples.includes(String(v))) examples.push(String(v)); }
  }
  const filled = rows - blank;
  return { rows, blank, missing, examples, matched: filled ? (filled - missing) / filled : 1 };
}

/** The same relationship looked at from the other side (One to many is Many to one with the tables swapped). */
export const swapped = (r: Relationship): Partial<Relationship> => ({ fromTable: r.toTable, fromColumn: r.toColumn, toTable: r.fromTable, toColumn: r.fromColumn });

/** The right-click menu of a relationship, in the diagram and in the list: every setting is one click away. */
export function relationshipMenu(r: Relationship, onEdit: () => void, tname: (id: string) => string): MenuItem[] {
  const s = useStore.getState();
  const card = r.cardinality ?? 'manyToOne';
  const both = r.crossFilter === 'both' || card === 'oneToOne';
  const set = (patch: Partial<Relationship>, what: string) => { s.updateRelationship(r.id, patch); s.toast(`${tname(r.fromTable)}[${r.fromColumn}] to ${tname(r.toTable)}[${r.toColumn}]: ${what}.`, 'success'); };
  const otherActive = s.wb.relationships.find(x => x.id !== r.id && x.active && [x.fromTable, x.toTable].sort().join() === [r.fromTable, r.toTable].sort().join());
  return [
    { header: `${tname(r.fromTable)}[${r.fromColumn}] → ${tname(r.toTable)}[${r.toColumn}]` },
    { label: 'Edit relationship…', icon: <Pencil className="h-4 w-4" />, shortcut: 'Double-click', onClick: onEdit },
    { divider: true },
    { label: 'Many to one (* : 1)', checked: card === 'manyToOne', onClick: () => set({ cardinality: undefined }, 'many to one') },
    { label: 'One to many (1 : *)', title: 'The same as many to one with the tables the other way round', onClick: () => set({ ...swapped(r), cardinality: undefined }, 'one to many (the sides were swapped)') },
    { label: 'One to one (1 : 1)', checked: card === 'oneToOne', onClick: () => set({ cardinality: 'oneToOne' }, 'one to one') },
    { label: 'Many to many (* : *)', checked: card === 'manyToMany', onClick: () => set({ cardinality: 'manyToMany' }, 'many to many') },
    { divider: true },
    { label: `Filter one way (${tname(r.toTable)} filters ${tname(r.fromTable)})`, checked: !both, disabled: card === 'oneToOne', onClick: () => set({ crossFilter: undefined }, 'filters one way') },
    { label: 'Filter both ways', checked: both, disabled: card === 'oneToOne', onClick: () => set({ crossFilter: 'both' }, 'filters both ways') },
    { label: r.active ? 'Make inactive' : 'Make active', title: !r.active && otherActive ? 'The other active relationship between these tables becomes inactive' : undefined, onClick: () => {
      // one undo step: only one relationship between two tables can be active
      s.commit('Edit relationship', wb => ({ ...wb, relationships: wb.relationships.map(x => (x.id === r.id ? { ...x, active: !r.active } : !r.active && x.id === otherActive?.id ? { ...x, active: false } : x)) }));
      s.toast(`${tname(r.fromTable)}[${r.fromColumn}] to ${tname(r.toTable)}[${r.toColumn}]: ${r.active ? 'inactive (used only by USERELATIONSHIP)' : otherActive ? 'active, and the other one between these tables is now inactive' : 'active'}.`, 'success');
    } },
    { label: 'Swap the sides', icon: <ArrowLeftRight className="h-4 w-4" />, onClick: () => set(swapped(r), 'sides swapped') },
    { divider: true },
    { label: 'Delete relationship', icon: <Trash2 className="h-4 w-4" />, shortcut: 'Delete', danger: true, onClick: () => { s.deleteRelationship(r.id); s.toast('Relationship deleted. Ctrl+Z brings it back.', 'info'); } },
  ];
}

/** A relationship for two columns, the direction and cardinality read from which side has unique values. */
export function relationshipFor(model: Model, a: { table: string; column: string }, b: { table: string; column: string }): Omit<Relationship, 'id'> {
  const ua = uniqueness(model, a.table, a.column).unique, ub = uniqueness(model, b.table, b.column).unique;
  if (ua && !ub) return { fromTable: b.table, fromColumn: b.column, toTable: a.table, toColumn: a.column, active: true };
  const cardinality: RelCardinality | undefined = ua && ub ? 'oneToOne' : !ub ? 'manyToMany' : undefined;
  return { fromTable: a.table, fromColumn: a.column, toTable: b.table, toColumn: b.column, active: true, ...(cardinality ? { cardinality } : {}) };
}

/** Starting positions: fact tables on the left, tables they look up to the right, the rest in a grid. */
function autoLayout(tables: Table[], rels: Relationship[], height: (t: Table) => number): Map<string, { x: number; y: number }> {
  const out = new Map<string, { x: number; y: number }>();
  const facts = tables.filter(t => rels.some(r => r.fromTable === t.id) && !rels.some(r => r.toTable === t.id));
  const dims = tables.filter(t => !facts.includes(t));
  let y = 16;
  facts.forEach(t => { out.set(t.id, { x: 16, y }); y += height(t) + GAP_Y; });
  const cols = facts.length ? 1 : 3;
  const colY = Array(cols).fill(16);
  dims.forEach((t, i) => {
    const c = i % cols;
    out.set(t.id, { x: (facts.length ? 16 + W + GAP_X * 1.6 : 16) + c * (W + GAP_X), y: colY[c] });
    colY[c] += height(t) + GAP_Y;
  });
  return out;
}

export function ModelDiagram({ selected, onSelect, onCalendar }: { selected?: string; onSelect: (relId: string | undefined) => void; onCalendar: () => void }) {
  const tables = useStore(s => s.wb.tables);
  const rels = useStore(s => s.wb.relationships);
  const saved = useStore(s => s.wb.modelLayout);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const s = useStore.getState;
  const [open, setOpen] = useState<Record<string, boolean>>({});
  const [drag, setDrag] = useState<{ tid: string; dx: number; dy: number; x: number; y: number } | null>(null);
  const [link, setLink] = useState<{ tid: string; col: string; x: number; y: number; over?: { tid: string; col: string } } | null>(null);
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  const [hot, setHot] = useState<string | undefined>();
  const box = useRef<HTMLDivElement>(null);
  // Fixed: the diagram stays put, and a finger or the mouse moves tables and draws relationships.
  // Zoom: pinch, Ctrl+wheel or the buttons zoom in and out, and dragging moves around the diagram;
  // the tables cannot be moved or related, so a pan never becomes a relationship by mistake.
  // Fixed keeps the zoom it was left at, so zoom out to see everything, then fix it and draw.
  const [zoomOn, setZoomOn] = useState(false);
  const [z, setZ] = useState(1);
  const zRef = useRef(1);
  zRef.current = z;
  // the point under the fingers (or the pointer) stays put while the zoom changes
  const keepAt = useRef<{ x: number; y: number; cx: number; cy: number } | null>(null);
  const zoomTo = (next: number, at?: { clientX: number; clientY: number }) => {
    const el = box.current;
    const nz = Math.round(Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, next)) * 100) / 100;
    if (!el || nz === zRef.current) return;
    const r = el.getBoundingClientRect();
    const cx = at ? at.clientX - r.left : el.clientWidth / 2, cy = at ? at.clientY - r.top : el.clientHeight / 2;
    keepAt.current = { x: (el.scrollLeft + cx) / zRef.current, y: (el.scrollTop + cy) / zRef.current, cx, cy };
    zRef.current = nz;
    setZ(nz);
  };
  useLayoutEffect(() => {
    const el = box.current, k = keepAt.current;
    keepAt.current = null;
    if (el && k) { el.scrollLeft = k.x * z - k.cx; el.scrollTop = k.y * z - k.cy; }
  }, [z]);

  const cols = useMemo(() => {
    const m = new Map<string, { name: string; type: ReturnType<typeof model.columnType>; key: boolean }[]>();
    for (const t of tables) {
      const ds = model.dataset(t.id);
      const keys = new Set(rels.flatMap(r => (r.fromTable === t.id ? [r.fromColumn.toLowerCase()] : r.toTable === t.id ? [r.toColumn.toLowerCase()] : [])));
      const list = (ds?.headers ?? []).map((h, i) => ({ name: h, type: ds!.types[i], key: keys.has(h.toLowerCase()) || t.dateTable?.column.toLowerCase() === h.toLowerCase() }));
      // related columns first, so lines meet visible rows
      m.set(t.id, [...list.filter(c => c.key), ...list.filter(c => !c.key)]);
    }
    return m;
  }, [tables, rels, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const shown = (tid: string) => { const all = cols.get(tid) ?? []; return open[tid] ? all : all.slice(0, SHOW); };
  const height = (t: Table) => HEAD + shown(t.id).length * ROW + ((cols.get(t.id)?.length ?? 0) > SHOW ? ROW : 0) + 4;
  const auto = useMemo(() => autoLayout(tables, rels, height), [tables.length, rels.length, open, cols]); // eslint-disable-line react-hooks/exhaustive-deps
  const posOf = (tid: string) => (drag?.tid === tid ? { x: drag.x, y: drag.y } : saved?.[tid] ?? auto.get(tid) ?? { x: 16, y: 16 });

  const anchor = (tid: string, col: string, towardsX: number) => {
    const p = posOf(tid);
    const i = shown(tid).findIndex(c => c.name.toLowerCase() === col.toLowerCase());
    const y = i < 0 ? p.y + HEAD / 2 : p.y + HEAD + i * ROW + ROW / 2;
    const right = towardsX > p.x + W / 2;
    return { x: right ? p.x + W : p.x, y, right };
  };

  /** a screen point in the diagram's own (unzoomed) units */
  const local = (e: { clientX: number; clientY: number }) => {
    const r = box.current!.getBoundingClientRect();
    return { x: (e.clientX - r.left + box.current!.scrollLeft) / zRef.current, y: (e.clientY - r.top + box.current!.scrollTop) / zRef.current };
  };
  const columnAt = (e: { clientX: number; clientY: number }) => {
    const el = document.elementFromPoint(e.clientX, e.clientY)?.closest('[data-col]') as HTMLElement | null;
    return el ? { tid: el.dataset.tid!, col: el.dataset.col! } : undefined;
  };

  const name = (id: string) => tables.find(t => t.id === id)?.name ?? '?';
  /** Relate two columns, reading which side is the one side from the data. */
  const relate = (x: { table: string; column: string }, y: { table: string; column: string }) => {
    const r = relationshipFor(model, x, y);
    const same = rels.find(q => q.fromTable === r.fromTable && q.toTable === r.toTable && q.fromColumn.toLowerCase() === r.fromColumn.toLowerCase() && q.toColumn.toLowerCase() === r.toColumn.toLowerCase());
    if (same) { onSelect(same.id); s().toast('These columns are already related.', 'info'); return; }
    const dup = rels.find(q => [q.fromTable, q.toTable].sort().join() === [r.fromTable, r.toTable].sort().join() && q.active);
    s().addRelationship({ ...r, active: !dup });
    const m = keyMatch(model, r);
    const gaps = m.missing ? ` ${m.missing} ${name(r.fromTable)} row${m.missing === 1 ? ' has a' : 's have'} ${r.fromColumn} not found in ${name(r.toTable)}${m.examples.length ? ` (e.g. ${m.examples.join(', ')})` : ''}.` : '';
    s().toast(`Related ${name(r.fromTable)}[${r.fromColumn}] to ${name(r.toTable)}[${r.toColumn}], ${CARD_LABEL[r.cardinality ?? 'manyToOne'].toLowerCase()}${dup ? ', inactive because these tables are already related' : ''}.${gaps}`, m.missing ? 'info' : 'success');
  };
  const setTable = (tid: string, fn: (t: Table) => Table, label: string) => s().commit(label, wb => ({ ...wb, tables: wb.tables.map(t => (t.id === tid ? fn(t) : t)) }));
  const markDate = (tid: string, col: string | undefined) => {
    setTable(tid, t => ({ ...t, dateTable: col ? { column: col, fiscalYearStart: t.dateTable?.fiscalYearStart ?? s().wb.settings.fiscalYearStart ?? 1 } : undefined }), col ? 'Mark as date table' : 'Unmark date table');
    s().toast(col ? `${name(tid)} is now the date table, on ${col}. Time intelligence (TOTALYTD, SAMEPERIODLASTYEAR) uses it.` : `${name(tid)} is no longer a date table.`, 'success');
  };
  const relsOf = (tid: string) => rels.filter(r => r.fromTable === tid || r.toTable === tid);
  const relLabel = (r: Relationship) => `${name(r.fromTable)}[${r.fromColumn}] → ${name(r.toTable)}[${r.toColumn}]${r.active ? '' : ' (inactive)'}`;
  /** Columns of the other tables to relate one column to, the same name first. */
  const relateTargets = (tid: string, col: string): MenuItem[] => tables.filter(t => t.id !== tid).map(t => {
    const list = (cols.get(t.id) ?? []).map(c => c.name);
    const firstSame = [...list.filter(h => h.toLowerCase() === col.toLowerCase()), ...list.filter(h => h.toLowerCase() !== col.toLowerCase())];
    return { label: t.name, submenu: firstSame.map(h => ({ label: h, checked: rels.some(r => (r.fromTable === tid && r.fromColumn === col && r.toTable === t.id && r.toColumn === h) || (r.toTable === tid && r.toColumn === col && r.fromTable === t.id && r.fromColumn === h)), onClick: () => relate({ table: tid, column: col }, { table: t.id, column: h }) })) };
  });
  const open1 = (e: { preventDefault(): void; stopPropagation(): void; clientX: number; clientY: number }, items: MenuItem[]) => { e.preventDefault(); e.stopPropagation(); setMenu({ x: e.clientX, y: e.clientY, items }); };
  const tableMenu = (t: Table): MenuItem[] => {
    const list = cols.get(t.id) ?? [];
    const dates = list.filter(c => c.type === 'date');
    const mine = relsOf(t.id);
    return [
      { header: t.name },
      ...(list.length > SHOW ? [{ label: open[t.id] ? 'Show fewer columns' : `Show all ${list.length} columns`, icon: open[t.id] ? <ChevronUp className="h-4 w-4" /> : <ChevronDown className="h-4 w-4" />, onClick: () => setOpen(o => ({ ...o, [t.id]: !o[t.id] })) }] : []),
      { label: 'Mark as date table', icon: <CalendarDays className="h-4 w-4" />, disabled: !dates.length, title: dates.length ? undefined : 'This table has no date column', submenu: [
        ...dates.map(c => ({ label: c.name, checked: t.dateTable?.column.toLowerCase() === c.name.toLowerCase(), onClick: () => markDate(t.id, c.name) })),
        ...(t.dateTable ? [{ divider: true } as const, { label: 'Not a date table', onClick: () => markDate(t.id, undefined) }] : []),
      ] },
      { divider: true },
      { label: 'New relationship from', icon: <Link2 className="h-4 w-4" />, submenu: list.map(c => ({ label: c.name, submenu: relateTargets(t.id, c.name) })) },
      { label: `Relationships (${mine.length})`, disabled: !mine.length, submenu: mine.map(r => ({ label: relLabel(r), submenu: relationshipMenu(r, () => onSelect(r.id), name) })) },
      { divider: true },
      ...(saved?.[t.id] ? [{ label: 'Put back in the tidy layout', onClick: () => s().commit('Move table', wb => { const m = { ...(wb.modelLayout ?? {}) }; delete m[t.id]; return { ...wb, modelLayout: Object.keys(m).length ? m : undefined }; }) }] : []),
      { label: `Remove ${mine.length === 1 ? 'its relationship' : `its ${mine.length || ''} relationships`.replace('  ', ' ')}`, icon: <Unlink className="h-4 w-4" />, danger: true, disabled: !mine.length, onClick: () => {
        const ids = new Set(mine.map(r => r.id));
        s().commit('Delete relationships', wb => ({ ...wb, relationships: wb.relationships.filter(r => !ids.has(r.id)) }));
        if (selected && ids.has(selected)) onSelect(undefined);
        s().toast(`Removed ${mine.length} relationship${mine.length === 1 ? '' : 's'} of ${t.name}. Ctrl+Z brings them back.`, 'info');
      } },
    ];
  };
  const columnMenu = (t: Table, col: { name: string; type: string | null }): MenuItem[] => {
    const on = rels.filter(r => (r.fromTable === t.id && r.fromColumn.toLowerCase() === col.name.toLowerCase()) || (r.toTable === t.id && r.toColumn.toLowerCase() === col.name.toLowerCase()));
    const u = uniqueness(model, t.id, col.name);
    return [
      { header: `${t.name}[${col.name}] · ${u.count} values${u.unique ? ', all different' : ', some repeat'}` },
      { label: 'Relate to', icon: <Link2 className="h-4 w-4" />, disabled: tables.length < 2, submenu: relateTargets(t.id, col.name) },
      ...on.map(r => ({ label: relLabel(r), submenu: relationshipMenu(r, () => onSelect(r.id), name) })),
      ...(col.type === 'date' ? [{ divider: true } as const, { label: t.dateTable?.column.toLowerCase() === col.name.toLowerCase() ? 'Not a date table' : 'Mark as date table on this column', icon: <CalendarDays className="h-4 w-4" />, onClick: () => markDate(t.id, t.dateTable?.column.toLowerCase() === col.name.toLowerCase() ? undefined : col.name) }] : []),
    ];
  };
  const keys = (e: ReactKeyboardEvent) => {
    const r = rels.find(x => x.id === selected);
    if (!r || (e.target as HTMLElement).closest('input,select,textarea')) return;
    if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); s().deleteRelationship(r.id); onSelect(undefined); s().toast('Relationship deleted. Ctrl+Z brings it back.', 'info'); }
    else if (e.key === 'Escape') onSelect(undefined);
  };
  const lit = (tid: string, col: string) => [hot, selected].some(id => { const r = id && rels.find(x => x.id === id); return !!r && ((r.fromTable === tid && r.fromColumn.toLowerCase() === col.toLowerCase()) || (r.toTable === tid && r.toColumn.toLowerCase() === col.toLowerCase())); });

  useEffect(() => {
    if (!drag && !link) return;
    const move = (e: PointerEvent) => {
      const p = local(e);
      if (drag) setDrag(d => d && { ...d, x: Math.max(0, p.x - d.dx), y: Math.max(0, p.y - d.dy) });
      if (link) { const over = columnAt(e); setLink(l => l && { ...l, x: p.x, y: p.y, over: over && over.tid !== l.tid ? over : undefined }); }
    };
    const up = (e: PointerEvent) => {
      if (drag) { s().moveModelCard(drag.tid, { x: Math.round(drag.x), y: Math.round(drag.y) }); setDrag(null); }
      if (link) {
        const over = columnAt(e);
        setLink(null);
        if (over && over.tid !== link.tid) relate({ table: link.tid, column: link.col }, { table: over.tid, column: over.col });
      }
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
    return () => { window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); };
  }, [drag, link]); // eslint-disable-line react-hooks/exhaustive-deps

  const all = tables.map(t => ({ t, p: posOf(t.id), h: height(t) }));
  const width = Math.max(720, ...all.map(a => a.p.x + W + 40));
  const totalH = Math.max(320, ...all.map(a => a.p.y + a.h + 30));
  const boxH = Math.min(totalH, 560);
  /** the zoom that shows every table at once */
  const fit = () => {
    const el = box.current;
    if (!el) return;
    const w = Math.max(...all.map(a => a.p.x + W), 200) + 16, h = Math.max(...all.map(a => a.p.y + a.h), 120) + 16;
    keepAt.current = null;
    const nz = Math.round(Math.max(MIN_ZOOM, Math.min(1, el.clientWidth / w, el.clientHeight / h)) * 100) / 100;
    zRef.current = nz;
    setZ(nz);
    requestAnimationFrame(() => { el.scrollLeft = 0; el.scrollTop = 0; });
  };

  // Zoom mode: two fingers pinch, Ctrl (or a trackpad pinch) with the wheel zooms, and the mouse drags the view
  useEffect(() => {
    const el = box.current;
    if (!el || !zoomOn) return;
    let pinch: { d: number; z: number } | null = null;
    const dist = (t: TouchList) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
    const mid = (t: TouchList) => ({ clientX: (t[0].clientX + t[1].clientX) / 2, clientY: (t[0].clientY + t[1].clientY) / 2 });
    const tStart = (e: TouchEvent) => { if (e.touches.length === 2) { pinch = { d: dist(e.touches) || 1, z: zRef.current }; e.preventDefault(); } };
    const tMove = (e: TouchEvent) => {
      if (!pinch || e.touches.length !== 2) return;
      e.preventDefault(); // the page itself does not zoom
      zoomTo(pinch.z * dist(e.touches) / pinch.d, mid(e.touches));
    };
    const tEnd = (e: TouchEvent) => { if (e.touches.length < 2) pinch = null; };
    const wheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return; // a plain wheel scrolls
      e.preventDefault();
      zoomTo(zRef.current * Math.exp(-e.deltaY * 0.01), e);
    };
    // Safari's own pinch gesture on a Mac trackpad
    const gesture = (e: Event) => e.preventDefault();
    el.addEventListener('touchstart', tStart, { passive: false });
    el.addEventListener('touchmove', tMove, { passive: false });
    el.addEventListener('touchend', tEnd);
    el.addEventListener('touchcancel', tEnd);
    el.addEventListener('wheel', wheel, { passive: false });
    el.addEventListener('gesturestart', gesture);
    el.addEventListener('gesturechange', gesture);
    return () => {
      el.removeEventListener('touchstart', tStart); el.removeEventListener('touchmove', tMove);
      el.removeEventListener('touchend', tEnd); el.removeEventListener('touchcancel', tEnd);
      el.removeEventListener('wheel', wheel);
      el.removeEventListener('gesturestart', gesture); el.removeEventListener('gesturechange', gesture);
    };
  }, [zoomOn]); // eslint-disable-line react-hooks/exhaustive-deps
  /** Zoom mode with a mouse: drag anywhere to move around the diagram. */
  const panWithMouse = (e: React.PointerEvent) => {
    if (!zoomOn || e.pointerType !== 'mouse' || e.button !== 0) return;
    const el = box.current!;
    const start = { x: e.clientX, y: e.clientY, l: el.scrollLeft, t: el.scrollTop };
    const move = (m: PointerEvent) => { el.scrollLeft = start.l - (m.clientX - start.x); el.scrollTop = start.t - (m.clientY - start.y); };
    const up = () => { window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  };

  return (
    <div className="mb-4 rounded-lg border border-slate-200 bg-white">
      <div className="flex flex-wrap items-center gap-2 border-b border-slate-100 px-3 py-2 text-xs text-slate-600">
        <span className="font-semibold text-slate-800">Model diagram</span>
        <span>{zoomOn
          ? 'Pinch or use the buttons to zoom, and drag to look around. Switch to Fixed to move tables and draw relationships.'
          : 'Drag a column onto a column of another table to relate them. Click a line to edit it, right-click it to change many to one, direction or active, Delete removes it. Right-click a table or column for more.'}</span>
        <span className="ml-auto flex flex-wrap items-center gap-2">
          <span role="group" aria-label="Diagram mode" className="inline-flex overflow-hidden rounded-md border border-slate-300">
            <button type="button" aria-pressed={!zoomOn} title="Fixed: the view stays put, and you can move tables and drag columns to relate them" onClick={() => setZoomOn(false)}
              className={cx('inline-flex h-7 items-center gap-1 px-2 text-xs', !zoomOn ? 'bg-blue-600 text-white' : 'bg-white text-slate-700 hover:bg-slate-50')}><Lock className="h-3.5 w-3.5" />Fixed</button>
            <button type="button" aria-pressed={zoomOn} title="Zoom: pinch, Ctrl+scroll or the buttons zoom in and out, and dragging moves around" onClick={() => setZoomOn(true)}
              className={cx('inline-flex h-7 items-center gap-1 border-l border-slate-300 px-2 text-xs', zoomOn ? 'bg-blue-600 text-white' : 'bg-white text-slate-700 hover:bg-slate-50')}><Move className="h-3.5 w-3.5" />Zoom</button>
          </span>
          {zoomOn && (
            <span className="inline-flex items-center gap-0.5">
              <Btn size="sm" variant="ghost" aria-label="Zoom out" title="Zoom out" disabled={z <= MIN_ZOOM} onClick={() => zoomTo(z / 1.25)}><ZoomOut className="h-3.5 w-3.5" /></Btn>
              <button type="button" className="h-7 min-w-[3rem] rounded px-1 text-xs tabular-nums text-slate-700 hover:bg-slate-100" title="Back to 100%" onClick={() => zoomTo(1)}>{Math.round(z * 100)}%</button>
              <Btn size="sm" variant="ghost" aria-label="Zoom in" title="Zoom in" disabled={z >= MAX_ZOOM} onClick={() => zoomTo(z * 1.25)}><ZoomIn className="h-3.5 w-3.5" /></Btn>
              <Btn size="sm" variant="ghost" title="Show every table at once" onClick={fit}><Maximize2 className="h-3.5 w-3.5" />Fit</Btn>
            </span>
          )}
          {!zoomOn && z !== 1 && <span className="text-xs tabular-nums text-slate-500">{Math.round(z * 100)}%</span>}
          <Btn size="sm" onClick={onCalendar}><CalendarDays className="h-3.5 w-3.5" />Calendar table</Btn>
          {saved && <Btn size="sm" variant="ghost" onClick={() => s().commit('Reset diagram layout', wb => ({ ...wb, modelLayout: undefined }))}>Tidy layout</Btn>}
        </span>
      </div>
      <div ref={box} tabIndex={0} onKeyDown={keys} onClick={e => { if (e.target === e.currentTarget || (e.target as HTMLElement).dataset.bg) onSelect(undefined); }} onPointerDown={panWithMouse} data-zoom={zoomOn ? 'on' : 'off'}
        className={cx('relative overflow-auto outline-none bg-[radial-gradient(circle,#e2e8f0_1px,transparent_1px)] [background-size:16px_16px]', zoomOn && 'cursor-grab active:cursor-grabbing')} style={{ height: boxH }}>
        {/* the zoomed size, so the box scrolls over all of it; the diagram inside is drawn at its own size and scaled */}
        <div className="relative" data-bg="1" style={{ width: width * z, height: totalH * z }}>
        <div className="absolute left-0 top-0 origin-top-left" data-bg="1" style={{ width, height: totalH, transform: z === 1 ? undefined : `scale(${z})` }}>
          <svg width={width} height={totalH} className="absolute left-0 top-0" data-bg="1">
            <defs>
              <marker id="mdl-arrow" viewBox="0 0 10 10" refX="5" refY="5" markerWidth="9" markerHeight="9" orient="auto-start-reverse"><path d="M0 1 L9 5 L0 9 z" fill="#2563eb" /></marker>
            </defs>
            {rels.map(r => {
              if (!tables.some(t => t.id === r.fromTable) || !tables.some(t => t.id === r.toTable)) return null;
              const pf = posOf(r.fromTable), pt = posOf(r.toTable);
              const a = anchor(r.fromTable, r.fromColumn, pt.x + W / 2), b = anchor(r.toTable, r.toColumn, pf.x + W / 2);
              const bend = Math.max(40, Math.abs(b.x - a.x) / 2);
              const c1 = a.x + (a.right ? bend : -bend), c2 = b.x + (b.right ? bend : -bend);
              const d = `M${a.x} ${a.y} C${c1} ${a.y} ${c2} ${b.y} ${b.x} ${b.y}`;
              const mx = (a.x + 3 * c1 + 3 * c2 + b.x) / 8, my = (a.y + b.y) / 2;
              const sel = r.id === selected, isHot = r.id === hot;
              const both = r.crossFilter === 'both' || r.cardinality === 'oneToOne';
              const [ea, eb] = ends(r.cardinality);
              const dir = b.x < a.x ? -1 : 1;
              return (
                <g key={r.id} className="cursor-pointer" data-rel={r.id} onClick={e => { e.stopPropagation(); box.current?.focus({ preventScroll: true }); onSelect(r.id); }}
                  onDoubleClick={e => { e.stopPropagation(); onSelect(r.id); }} onMouseEnter={() => setHot(r.id)} onMouseLeave={() => setHot(h => (h === r.id ? undefined : h))}
                  onContextMenu={e => { box.current?.focus({ preventScroll: true }); onSelect(r.id); open1(e, relationshipMenu(r, () => onSelect(r.id), name)); }}>
                  <path d={d} fill="none" stroke="transparent" strokeWidth={14} />
                  <path d={d} fill="none" stroke={sel ? '#1d4ed8' : isHot ? '#2563eb' : r.active ? '#3b82f6' : '#94a3b8'} strokeWidth={sel ? 2.5 : isHot ? 2.2 : 1.6} strokeDasharray={r.active ? undefined : '6 4'} />
                  {/* filters flow from the one side to the many side; Both adds the other way */}
                  <line x1={mx + 14 * dir} y1={my} x2={mx - 14 * dir} y2={my} stroke="transparent" markerEnd="url(#mdl-arrow)" markerStart={both ? 'url(#mdl-arrow)' : undefined} />
                  <rect x={a.x + (a.right ? 4 : -16)} y={a.y - 17} width={12} height={13} rx={3} fill="white" />
                  <text x={a.x + (a.right ? 10 : -10)} y={a.y - 6} fontSize="12" fontWeight="700" textAnchor="middle" fill="#1e40af">{ea}</text>
                  <rect x={b.x + (b.right ? 4 : -16)} y={b.y - 17} width={12} height={13} rx={3} fill="white" />
                  <text x={b.x + (b.right ? 10 : -10)} y={b.y - 6} fontSize="12" fontWeight="700" textAnchor="middle" fill="#1e40af">{eb}</text>
                  <title>{`${name(r.fromTable)}[${r.fromColumn}] to ${name(r.toTable)}[${r.toColumn}]: ${CARD_LABEL[r.cardinality ?? 'manyToOne']}, ${both ? 'filters both ways' : 'single direction'}${r.active ? '' : ', inactive'}. Right-click to change it.`}</title>
                </g>
              );
            })}
            {link && (() => { const a = anchor(link.tid, link.col, link.x); return <path d={`M${a.x} ${a.y} L${link.x} ${link.y}`} stroke="#2563eb" strokeWidth={2} strokeDasharray="5 4" fill="none" />; })()}
          </svg>
          {all.map(({ t, p }) => {
            const list = cols.get(t.id) ?? [];
            const more = list.length - SHOW;
            return (
              <div key={t.id} className={cx('absolute select-none overflow-hidden rounded-lg border bg-white shadow-sm', drag?.tid === t.id ? 'border-blue-400 shadow-lg' : 'border-slate-300')} style={{ left: p.x, top: p.y, width: W }}>
                <div className={cx('flex items-center gap-1.5 px-2.5 text-sm font-semibold text-white', !zoomOn && 'cursor-grab touch-none', t.dateTable ? 'bg-emerald-600' : 'bg-blue-600')} style={{ height: HEAD }}
                  onPointerDown={e => { if (e.button !== 0 || zoomOn) return; e.preventDefault(); const q = local(e); setDrag({ tid: t.id, dx: q.x - p.x, dy: q.y - p.y, x: p.x, y: p.y }); }}
                  onContextMenu={e => open1(e, tableMenu(t))} onDoubleClick={() => list.length > SHOW && setOpen(o => ({ ...o, [t.id]: !o[t.id] }))}>
                  {t.dateTable && <CalendarDays className="h-3.5 w-3.5" />}<span className="flex-1 truncate">{t.name}</span><span className="text-[11px] font-normal opacity-80">{Math.max(0, t.endRow - t.headerRow)} rows</span>
                </div>
                {shown(t.id).map(c => (
                  <div key={c.name} data-tid={t.id} data-col={c.name} title="Drag onto a column of another table to relate them, or right-click"
                    onPointerDown={e => { if (e.button !== 0 || zoomOn) return; e.preventDefault(); const q = local(e); setLink({ tid: t.id, col: c.name, x: q.x, y: q.y }); }}
                    onContextMenu={e => open1(e, columnMenu(t, c))}
                    className={cx('flex items-center gap-1.5 border-t', !zoomOn && 'cursor-crosshair touch-none', 'border-slate-100 px-2.5 text-xs text-slate-700 hover:bg-blue-50', lit(t.id, c.name) && 'bg-amber-50 font-semibold text-slate-900', link?.over?.tid === t.id && link.over.col === c.name && 'bg-blue-100 ring-1 ring-inset ring-blue-400')} style={{ height: ROW }}>
                    <span className="text-slate-400">{typeIcon(c.type, 'h-3 w-3')}</span>
                    <span className="flex-1 truncate">{c.name}</span>
                    {c.key && <Key className="h-3 w-3 text-amber-500" />}
                  </div>
                ))}
                {more > 0 && (
                  <button type="button" className="flex w-full items-center justify-center gap-1 border-t border-slate-100 text-[11px] text-blue-700 hover:bg-slate-50" style={{ height: ROW }} onClick={() => setOpen(o => ({ ...o, [t.id]: !o[t.id] }))}>
                    {open[t.id] ? <><ChevronUp className="h-3 w-3" />Show fewer</> : <><ChevronDown className="h-3 w-3" />{more} more column{more === 1 ? '' : 's'}</>}
                  </button>
                )}
              </div>
            );
          })}
        </div>
        </div>
      </div>
      {menu && <ContextMenu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} />}
    </div>
  );
}

/** Edit one relationship, as Power BI's Edit relationship dialog: both tables and columns, cardinality (including one to many),
 *  filter direction, active, and how many keys find a match. */
export function RelationshipEditor({ rel, onClose }: { rel: Relationship; onClose: () => void }) {
  const tables = useStore(s => s.wb.tables);
  const rels = useStore(s => s.wb.relationships);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const s = useStore.getState;
  const name = (id: string) => tables.find(t => t.id === id)?.name ?? '?';
  const headers = (tid: string) => model.dataset(tid)?.headers ?? [];
  const card = rel.cardinality ?? 'manyToOne';
  const toUnique = uniqueness(model, rel.toTable, rel.toColumn).unique, fromUnique = uniqueness(model, rel.fromTable, rel.fromColumn).unique;
  const match = useMemo(() => keyMatch(model, rel), [model, gen, rel.fromTable, rel.fromColumn, rel.toTable, rel.toColumn]); // eslint-disable-line react-hooks/exhaustive-deps
  const warn = card === 'manyToOne' && !toUnique ? (fromUnique ? `${name(rel.toTable)}[${rel.toColumn}] repeats but ${name(rel.fromTable)}[${rel.fromColumn}] does not, so the sides look the wrong way round.` : `${name(rel.toTable)}[${rel.toColumn}] has repeated values, so this works best as many to many.`)
    : card === 'oneToOne' && !(toUnique && fromUnique) ? 'Both columns need unique values for one to one.' : null;
  const other = rels.find(x => x.id !== rel.id && x.active && [x.fromTable, x.toTable].sort().join() === [rel.fromTable, rel.toTable].sort().join());
  const set = (p: Partial<Relationship>) => s().updateRelationship(rel.id, p);
  const sideTable = (side: 'from' | 'to', tid: string) => {
    const old = side === 'from' ? rel.fromColumn : rel.toColumn;
    const h = headers(tid);
    const col = h.find(x => x.toLowerCase() === old.toLowerCase()) ?? h.find(x => x.toLowerCase() === (side === 'from' ? rel.toColumn : rel.fromColumn).toLowerCase()) ?? h[0] ?? '';
    set(side === 'from' ? { fromTable: tid, fromColumn: col } : { toTable: tid, toColumn: col });
  };
  const setActive = (b: boolean) => {
    s().commit('Edit relationship', wb => ({ ...wb, relationships: wb.relationships.map(x => (x.id === rel.id ? { ...x, active: b } : b && x.id === other?.id ? { ...x, active: false } : x)) }));
    if (b && other) s().toast(`The other relationship between ${name(rel.fromTable)} and ${name(rel.toTable)} is now inactive; only one can be active.`, 'info');
  };
  const pct = Math.round(match.matched * 1000) / 10;
  return (
    <div className="mb-4 rounded-lg border border-blue-200 bg-blue-50/50 p-3">
      <div className="mb-2 flex items-center gap-2 text-sm">
        <span className="font-semibold text-slate-800">Edit relationship</span>
        <span className="font-mono text-xs text-slate-600">{name(rel.fromTable)}[{rel.fromColumn}] → {name(rel.toTable)}[{rel.toColumn}]</span>
        <button type="button" className="ml-auto text-xs text-slate-500 hover:text-slate-800" onClick={onClose}>Close (Esc)</button>
      </div>
      <div className="grid items-end gap-2 sm:grid-cols-[1fr_1fr_auto_1fr_1fr]">
        <Field label={card === 'manyToMany' ? 'Table' : 'Many side table'}><Select value={rel.fromTable} onChange={v => sideTable('from', v)} options={tables.filter(t => t.id !== rel.toTable).map(t => ({ value: t.id, label: t.name }))} /></Field>
        <Field label="Column"><Select value={rel.fromColumn} onChange={v => set({ fromColumn: v })} options={headers(rel.fromTable).map(h => ({ value: h, label: h }))} /></Field>
        <button type="button" title="Swap the sides" aria-label="Swap the sides" className="mb-1 rounded p-1.5 text-slate-500 hover:bg-white hover:text-blue-700" onClick={() => set(swapped(rel))}><ArrowLeftRight className="h-4 w-4" /></button>
        <Field label={card === 'manyToMany' ? 'Table' : 'One side table'}><Select value={rel.toTable} onChange={v => sideTable('to', v)} options={tables.filter(t => t.id !== rel.fromTable).map(t => ({ value: t.id, label: t.name }))} /></Field>
        <Field label="Column"><Select value={rel.toColumn} onChange={v => set({ toColumn: v })} options={headers(rel.toTable).map(h => ({ value: h, label: h }))} /></Field>
      </div>
      <div className="mt-2 grid items-end gap-3 sm:grid-cols-[1fr_1fr_auto_auto]">
        <Field label="Cardinality">
          <Select value={card} onChange={v => (v === 'oneToMany' ? set({ ...swapped(rel), cardinality: undefined }) : set({ cardinality: v === 'manyToOne' ? undefined : v as RelCardinality }))}
            options={[{ value: 'manyToOne', label: CARD_LABEL.manyToOne }, { value: 'oneToMany', label: 'One to many (1 : *), swaps the sides' }, { value: 'oneToOne', label: CARD_LABEL.oneToOne }, { value: 'manyToMany', label: CARD_LABEL.manyToMany }]} />
        </Field>
        <Field label="Cross-filter direction">
          <Select value={rel.crossFilter === 'both' || card === 'oneToOne' ? 'both' : 'single'} disabled={card === 'oneToOne'} onChange={v => set({ crossFilter: v === 'both' ? 'both' : undefined })}
            options={[{ value: 'single', label: `Single (${name(rel.toTable)} filters ${name(rel.fromTable)})` }, { value: 'both', label: 'Both directions' }]} />
        </Field>
        <Checkbox checked={rel.active} onChange={setActive} label="Make this relationship active" className="mb-2" />
        <Btn variant="ghost" className="mb-0.5 text-red-600" onClick={() => { s().deleteRelationship(rel.id); onClose(); s().toast('Relationship deleted. Ctrl+Z brings it back.', 'info'); }}><Trash2 className="h-4 w-4" />Delete</Btn>
      </div>
      <p className={cx('mt-2 text-xs', match.missing ? 'text-amber-700' : 'text-emerald-700')}>
        {match.rows - match.blank === 0 ? `${name(rel.fromTable)}[${rel.fromColumn}] is empty.` : `${pct}% of ${name(rel.fromTable)} rows find a ${name(rel.toTable)} row`}
        {match.missing > 0 && `; ${match.missing.toLocaleString()} do not (e.g. ${match.examples.join(', ')}). They show as (Blank) in pivots.`}
        {match.blank > 0 && ` ${match.blank.toLocaleString()} row${match.blank === 1 ? ' has' : 's have'} no ${rel.fromColumn}.`}
      </p>
      {warn && <p className="mt-1 flex items-center gap-2 text-xs text-amber-700">{warn}{card === 'manyToOne' && !toUnique && fromUnique && <button type="button" className="text-blue-700 underline" onClick={() => set(swapped(rel))}>Swap the sides</button>}{card === 'manyToOne' && !toUnique && !fromUnique && <button type="button" className="text-blue-700 underline" onClick={() => set({ cardinality: 'manyToMany' })}>Make it many to many</button>}</p>}
      {!rel.active && <p className="mt-2 text-xs text-slate-600">Inactive relationships are used only where a measure asks for them, e.g. <code>CALCULATE([Sales], USERELATIONSHIP({name(rel.fromTable)}[{rel.fromColumn}], {name(rel.toTable)}[{rel.toColumn}]))</code>.</p>}
    </div>
  );
}
