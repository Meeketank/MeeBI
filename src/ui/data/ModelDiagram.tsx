// The model diagram: every table as a card with its columns and types. Drag a
// card by its title to move it; drag a column onto a column of another table
// to relate them. Lines show cardinality (1 and *), solid for active and
// dashed for inactive, with arrows for the direction filters flow.

import { useEffect, useMemo, useRef, useState } from 'react';
import { CalendarDays, ChevronDown, ChevronUp, Key, Trash2 } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Relationship, RelCardinality, Table } from '../../engine/types';
import { keyOf, type Model } from '../../engine/model';
import { typeIcon } from '../fields';
import { Btn, Checkbox, Field, Select, cx } from '../common';

const W = 220, HEAD = 32, ROW = 22, SHOW = 10, GAP_X = 120, GAP_Y = 28;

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
  const box = useRef<HTMLDivElement>(null);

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

  const local = (e: { clientX: number; clientY: number }) => {
    const r = box.current!.getBoundingClientRect();
    return { x: e.clientX - r.left + box.current!.scrollLeft, y: e.clientY - r.top + box.current!.scrollTop };
  };
  const columnAt = (e: { clientX: number; clientY: number }) => {
    const el = document.elementFromPoint(e.clientX, e.clientY)?.closest('[data-col]') as HTMLElement | null;
    return el ? { tid: el.dataset.tid!, col: el.dataset.col! } : undefined;
  };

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
        if (over && over.tid !== link.tid) {
          const r = relationshipFor(model, { table: link.tid, column: link.col }, { table: over.tid, column: over.col });
          const dup = rels.find(x => [x.fromTable, x.toTable].sort().join() === [r.fromTable, r.toTable].sort().join() && x.active);
          s().addRelationship({ ...r, active: !dup });
          const name = (id: string) => tables.find(t => t.id === id)?.name ?? '?';
          s().toast(`Related ${name(r.fromTable)}[${r.fromColumn}] to ${name(r.toTable)}[${r.toColumn}], ${CARD_LABEL[r.cardinality ?? 'manyToOne'].toLowerCase()}${dup ? ', inactive because these tables are already related' : ''}.`, 'success');
        }
      }
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
    return () => { window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); };
  }, [drag, link]); // eslint-disable-line react-hooks/exhaustive-deps

  const all = tables.map(t => ({ t, p: posOf(t.id), h: height(t) }));
  const width = Math.max(720, ...all.map(a => a.p.x + W + 40));
  const totalH = Math.max(320, ...all.map(a => a.p.y + a.h + 30));
  const name = (id: string) => tables.find(t => t.id === id)?.name ?? '?';

  return (
    <div className="mb-4 rounded-lg border border-slate-200 bg-white">
      <div className="flex flex-wrap items-center gap-2 border-b border-slate-100 px-3 py-2 text-xs text-slate-600">
        <span className="font-semibold text-slate-800">Model diagram</span>
        <span>Drag a column onto a column of another table to relate them. Drag a title to move a table. Click a line to edit it.</span>
        <span className="ml-auto flex items-center gap-2">
          <Btn size="sm" onClick={onCalendar}><CalendarDays className="h-3.5 w-3.5" />Calendar table</Btn>
          {saved && <Btn size="sm" variant="ghost" onClick={() => s().commit('Reset diagram layout', wb => ({ ...wb, modelLayout: undefined }))}>Tidy layout</Btn>}
        </span>
      </div>
      <div ref={box} className="relative overflow-auto bg-[radial-gradient(circle,#e2e8f0_1px,transparent_1px)] [background-size:16px_16px]" style={{ height: Math.min(totalH, 560) }}>
        <div className="relative" style={{ width, height: totalH }}>
          <svg width={width} height={totalH} className="absolute left-0 top-0">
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
              const sel = r.id === selected;
              const both = r.crossFilter === 'both' || r.cardinality === 'oneToOne';
              const [ea, eb] = ends(r.cardinality);
              const dir = b.x < a.x ? -1 : 1;
              return (
                <g key={r.id} className="cursor-pointer" onClick={() => onSelect(sel ? undefined : r.id)}>
                  <path d={d} fill="none" stroke="transparent" strokeWidth={14} />
                  <path d={d} fill="none" stroke={sel ? '#1d4ed8' : r.active ? '#3b82f6' : '#94a3b8'} strokeWidth={sel ? 2.5 : 1.6} strokeDasharray={r.active ? undefined : '6 4'} />
                  {/* filters flow from the one side to the many side; Both adds the other way */}
                  <line x1={mx + 14 * dir} y1={my} x2={mx - 14 * dir} y2={my} stroke="transparent" markerEnd="url(#mdl-arrow)" markerStart={both ? 'url(#mdl-arrow)' : undefined} />
                  <rect x={a.x + (a.right ? 4 : -16)} y={a.y - 17} width={12} height={13} rx={3} fill="white" />
                  <text x={a.x + (a.right ? 10 : -10)} y={a.y - 6} fontSize="12" fontWeight="700" textAnchor="middle" fill="#1e40af">{ea}</text>
                  <rect x={b.x + (b.right ? 4 : -16)} y={b.y - 17} width={12} height={13} rx={3} fill="white" />
                  <text x={b.x + (b.right ? 10 : -10)} y={b.y - 6} fontSize="12" fontWeight="700" textAnchor="middle" fill="#1e40af">{eb}</text>
                  <title>{`${name(r.fromTable)}[${r.fromColumn}] to ${name(r.toTable)}[${r.toColumn}]: ${CARD_LABEL[r.cardinality ?? 'manyToOne']}, ${both ? 'filters both ways' : 'single direction'}${r.active ? '' : ', inactive'}`}</title>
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
                <div className={cx('flex cursor-grab touch-none items-center gap-1.5 px-2.5 text-sm font-semibold text-white', t.dateTable ? 'bg-emerald-600' : 'bg-blue-600')} style={{ height: HEAD }}
                  onPointerDown={e => { e.preventDefault(); const q = local(e); setDrag({ tid: t.id, dx: q.x - p.x, dy: q.y - p.y, x: p.x, y: p.y }); }}>
                  {t.dateTable && <CalendarDays className="h-3.5 w-3.5" />}<span className="flex-1 truncate">{t.name}</span><span className="text-[11px] font-normal opacity-80">{Math.max(0, t.endRow - t.headerRow)} rows</span>
                </div>
                {shown(t.id).map(c => (
                  <div key={c.name} data-tid={t.id} data-col={c.name} title="Drag onto a column of another table to relate them"
                    onPointerDown={e => { e.preventDefault(); const q = local(e); setLink({ tid: t.id, col: c.name, x: q.x, y: q.y }); }}
                    className={cx('flex cursor-crosshair touch-none items-center gap-1.5 border-t border-slate-100 px-2.5 text-xs text-slate-700 hover:bg-blue-50', link?.over?.tid === t.id && link.over.col === c.name && 'bg-blue-100 ring-1 ring-inset ring-blue-400')} style={{ height: ROW }}>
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
  );
}

/** Edit one relationship: direction of filtering, cardinality, active or not. */
export function RelationshipEditor({ rel, onClose }: { rel: Relationship; onClose: () => void }) {
  const tables = useStore(s => s.wb.tables);
  const model = useStore(s => s.model);
  const s = useStore.getState;
  const name = (id: string) => tables.find(t => t.id === id)?.name ?? '?';
  const card = rel.cardinality ?? 'manyToOne';
  const toUnique = uniqueness(model, rel.toTable, rel.toColumn).unique, fromUnique = uniqueness(model, rel.fromTable, rel.fromColumn).unique;
  const warn = card === 'manyToOne' && !toUnique ? `${name(rel.toTable)}[${rel.toColumn}] has repeated values, so this works best as many to many.`
    : card === 'oneToOne' && !(toUnique && fromUnique) ? 'Both columns need unique values for one to one.' : null;
  return (
    <div className="mb-4 rounded-lg border border-blue-200 bg-blue-50/50 p-3">
      <div className="mb-2 flex items-center gap-2 text-sm">
        <span className="font-mono text-xs">{name(rel.fromTable)}[{rel.fromColumn}]</span><span className="text-slate-400">to</span><span className="font-mono text-xs">{name(rel.toTable)}[{rel.toColumn}]</span>
        <button type="button" className="ml-auto text-xs text-slate-500 hover:text-slate-800" onClick={onClose}>Close</button>
      </div>
      <div className="grid items-end gap-3 sm:grid-cols-[1fr_1fr_auto_auto]">
        <Field label="Cardinality">
          <Select value={card} onChange={v => s().updateRelationship(rel.id, { cardinality: v === 'manyToOne' ? undefined : v as RelCardinality })} options={(Object.keys(CARD_LABEL) as RelCardinality[]).map(k => ({ value: k, label: CARD_LABEL[k] }))} />
        </Field>
        <Field label="Cross-filter direction">
          <Select value={rel.crossFilter === 'both' || card === 'oneToOne' ? 'both' : 'single'} disabled={card === 'oneToOne'} onChange={v => s().updateRelationship(rel.id, { crossFilter: v === 'both' ? 'both' : undefined })}
            options={[{ value: 'single', label: `Single (${name(rel.toTable)} filters ${name(rel.fromTable)})` }, { value: 'both', label: 'Both directions' }]} />
        </Field>
        <Checkbox checked={rel.active} onChange={b => s().updateRelationship(rel.id, { active: b })} label="Active" className="mb-2" />
        <Btn variant="ghost" className="mb-0.5 text-red-600" onClick={() => { s().deleteRelationship(rel.id); onClose(); }}><Trash2 className="h-4 w-4" />Delete</Btn>
      </div>
      {warn && <p className="mt-2 text-xs text-amber-700">{warn}</p>}
      {!rel.active && <p className="mt-2 text-xs text-slate-600">Inactive relationships are used only where a measure asks for them, e.g. <code>CALCULATE([Sales], USERELATIONSHIP({name(rel.fromTable)}[{rel.fromColumn}], {name(rel.toTable)}[{rel.toColumn}]))</code>.</p>}
    </div>
  );
}
