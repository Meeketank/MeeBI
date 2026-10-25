// Field list (tables → columns, measures) and field wells with drag & drop,
import { askText } from './ask';
// shared by the pivot builder and the report editor.

import { useEffect, useId, useMemo, useState, type ReactNode } from 'react';
import { ChevronDown, ChevronRight, Hash, Type, Calendar, Calculator, ToggleLeft, Search, X, GripVertical, Plus, Table2, Folder, ListTree, SlidersHorizontal } from 'lucide-react';
import { useStore } from '../store/store';
import type { FieldRef, Agg, DateLevel, VisualType } from '../engine/types';
import { LEVEL_LABEL, type ColType, type Model } from '../engine/model';
import { Popover, MenuList, cx, closedJustNowBy, type AnchorRect, type MenuItem } from './common';
import { perspectiveScope, pickedField } from '../engine/modelExtras';

const DND = 'application/x-meebi-field';
const DRAG_EVENT = 'meebi:field-drag';

/** The field being dragged from a field list, so the wells can show where it fits best. */
export function useDraggedField(): { field: FieldRef; type: ColType | 'measure' } | null {
  const [d, setD] = useState<{ field: FieldRef; type: ColType | 'measure' } | null>(null);
  useEffect(() => {
    const on = (e: Event) => setD((e as CustomEvent).detail ?? null);
    window.addEventListener(DRAG_EVENT, on);
    return () => window.removeEventListener(DRAG_EVENT, on);
  }, []);
  return d;
}

export function typeIcon(t: ColType | null | 'measure', cls = 'h-3.5 w-3.5') {
  if (t === 'measure') return <Calculator className={cx(cls, 'text-violet-600')} />;
  if (t === 'number') return <Hash className={cx(cls, 'text-emerald-600')} />;
  if (t === 'date') return <Calendar className={cx(cls, 'text-orange-500')} />;
  if (t === 'bool') return <ToggleLeft className={cx(cls, 'text-sky-600')} />;
  return <Type className={cx(cls, 'text-slate-500')} />;
}

export function useFieldCatalog() {
  const tables = useStore(s => s.wb.tables);
  const measures = useStore(s => s.wb.measures);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  return useMemo(() => tables.map(t => {
    const ds = model.dataset(t.id);
    return {
      table: t,
      // a big table's sheet holds a preview; the count is of every row
      rows: t.big?.rows ?? ds?.rowCount ?? 0,
      columns: (ds?.headers ?? []).map((h, i) => ({ name: h, type: ds!.types[i] })),
      measures: measures.filter(m => m.tableId === t.id),
    };
  }), [tables, measures, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
}

/** Default field ref for a column dropped into a well. */
export function defaultFieldFor(tableId: string, column: string, type: ColType, role: 'category' | 'value'): FieldRef {
  if (role === 'value') {
    // the column's Summarize by (set in the Data view) picks how it adds up; Don't summarize counts it
    const t = useStore.getState().wb.tables.find(x => x.id === tableId);
    const how = t?.summarizeBy ? Object.entries(t.summarizeBy).find(([k]) => k.toLowerCase() === column.toLowerCase())?.[1] : undefined;
    const AGG: Record<string, Agg> = { sum: 'sum', average: 'avg', count: 'count', distinctCount: 'countDistinct', min: 'min', max: 'max', none: 'count' };
    return { table: tableId, column, agg: how ? AGG[how] : type === 'number' ? 'sum' : 'count' };
  }
  return { table: tableId, column, dateLevel: type === 'date' ? 'yearMonth' : undefined };
}

export function FieldList({ onPick, compact, visualType }: { onPick?: (f: FieldRef, type: ColType | 'measure') => void; compact?: boolean; visualType?: VisualType }) {
  const catalog = useFieldCatalog();
  const [q, setQ] = useState('');
  const [closed, setClosed] = useState<Record<string, boolean>>({});
  const [kpiOnly, setKpiOnly] = useState(visualType === 'kpi');
  const ql = q.toLowerCase();
  // perspectives, hierarchies, field parameters and display folders (Data model > Model extras)
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const [persp, setPersp] = useState('');
  const scope = perspectiveScope(wb, persp || undefined);
  const params = (wb.fieldParams ?? []).filter(p => !ql || p.name.toLowerCase().includes(ql));
  const paramItem = (pid: string): { field: FieldRef; type: ColType | 'measure' } | null => {
    const p = wb.fieldParams?.find(x => x.id === pid);
    const f = p && pickedField(p);
    if (!f) return null;
    return { field: { ...f, param: pid }, type: f.measure ? 'measure' : model.columnType(f) ?? 'text' };
  };
  const byFolder = <T,>(items: T[], folder: (x: T) => string | undefined) => {
    const groups = new Map<string, T[]>();
    for (const x of items) { const k = folder(x)?.trim() ?? ''; (groups.get(k) ?? groups.set(k, []).get(k)!).push(x); }
    return [...groups.entries()].sort((a, b) => (a[0] ? 1 : 0) - (b[0] ? 1 : 0) || a[0].localeCompare(b[0]));
  };
  return (
    <div className="flex h-full min-h-0 flex-col">
      {!!wb.perspectives?.length && (
        <select value={persp} onChange={e => setPersp(e.target.value)} aria-label="Perspective" className="mb-2 h-7 shrink-0 rounded-md border border-slate-300 px-1 text-xs">
          <option value="">All fields</option>
          {wb.perspectives.map(p => <option key={p.id} value={p.id}>{p.name}</option>)}
        </select>
      )}
      <div className="relative mb-2 shrink-0">
        <Search className="pointer-events-none absolute left-2 top-2 h-3.5 w-3.5 text-slate-400" />
        <input value={q} onChange={e => setQ(e.target.value)} placeholder="Search fields" className="h-7 w-full rounded-md border border-slate-300 pl-7 pr-2 text-xs focus:border-blue-500 focus:outline-none" />
      </div>
      {visualType === 'kpi' && (
        <div className="mb-2 flex items-center justify-between rounded border border-blue-200/60 bg-blue-50/70 px-2 py-1 text-[11px] text-blue-800">
          <span>{kpiOnly ? 'KPI drop possibilities (Dates, Numbers & Measures)' : 'Showing all fields'}</span>
          <button
            type="button"
            onClick={() => setKpiOnly(x => !x)}
            className="text-[10px] font-semibold text-blue-600 underline hover:text-blue-900"
          >
            {kpiOnly ? 'Show all' : 'KPI only'}
          </button>
        </div>
      )}
      <div className="min-h-0 flex-1 overflow-auto">
        {catalog.length === 0 && (
          <p className="rounded-md bg-amber-50 p-2 text-xs text-amber-800">No tables yet. Select your data in a sheet and use <b>Insert &gt; Table</b> (Ctrl+T), or import a file. Tables are detected automatically.</p>
        )}
        {params.length > 0 && (
          <div className="mb-1">
            <div className="flex items-center gap-1 px-1 py-1 text-xs font-semibold text-slate-700"><SlidersHorizontal className="h-3.5 w-3.5 text-violet-600" />Field parameters</div>
            <div className="ml-4">
              {params.map(p => { const it = paramItem(p.id); return it && <FieldItem key={p.id} label={p.name} icon={<SlidersHorizontal className="h-3.5 w-3.5 text-violet-500" />} field={it.field} type={it.type} onPick={onPick} />; })}
            </div>
          </div>
        )}
        {catalog.filter(({ table }) => scope.table(table.id)).map(({ table, columns, measures: allMs, rows }) => {
          const measures = allMs.filter(m => scope.measure(m.id, table.id));
          let cols = columns.filter(c => !ql || c.name.toLowerCase().includes(ql) || table.name.toLowerCase().includes(ql));
          if (visualType === 'kpi' && kpiOnly && !ql) {
            cols = cols.filter(c => c.type === 'date' || c.type === 'number');
          }
          const ms = measures.filter(m => !ql || m.name.toLowerCase().includes(ql));
          const hs = (wb.hierarchies ?? []).filter(h => h.tableId === table.id && (!ql || h.name.toLowerCase().includes(ql)));
          if (ql && !cols.length && !ms.length && !hs.length) return null;
          const isClosed = closed[table.id] && !ql;
          return (
            <div key={table.id} className="mb-1">
              <button type="button" onClick={() => setClosed(c => ({ ...c, [table.id]: !c[table.id] }))} className="flex w-full items-center gap-1 rounded px-1 py-1 text-left text-xs font-semibold text-slate-700 hover:bg-slate-100">
                {isClosed ? <ChevronRight className="h-3.5 w-3.5" /> : <ChevronDown className="h-3.5 w-3.5" />}
                <Table2 className="h-3.5 w-3.5 text-blue-600" />
                <span className="flex-1 truncate">{table.name}</span>
                {!compact && <span className="font-normal text-slate-400">{rows.toLocaleString()}</span>}
              </button>
              {!isClosed && (
                <div className="ml-4">
                  {hs.map(h => (
                    <FieldItem key={h.id} label={h.name} icon={<ListTree className="h-3.5 w-3.5 text-blue-600" />} field={{ table: table.id, column: h.levels[0], hier: h.id }} type={columns.find(c => c.name === h.levels[0])?.type ?? 'text'} onPick={onPick} />
                  ))}
                  {byFolder(ms, m => m.folder).map(([folder, list]) => (
                    <FolderGroup key={`m${folder}`} folder={folder}>{list.map(m => <FieldItem key={m.id} label={m.name} icon={typeIcon('measure')} field={{ measure: m.id }} type="measure" onPick={onPick} />)}</FolderGroup>
                  ))}
                  {byFolder(cols, c => table.columnFolders?.[c.name]).map(([folder, list]) => (
                    <FolderGroup key={`c${folder}`} folder={folder}>{list.map(c => <FieldItem key={c.name} label={c.name} icon={typeIcon(c.type)} field={{ table: table.id, column: c.name }} type={c.type} onPick={onPick} />)}</FolderGroup>
                  ))}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

/** A display folder in the field list ("Money\\Margins" shows as Money / Margins). */
function FolderGroup({ folder, children }: { folder: string; children: ReactNode }) {
  if (!folder) return <>{children}</>;
  return (
    <div>
      <div className="flex items-center gap-1 px-1.5 py-[3px] text-[11px] font-medium text-slate-500"><Folder className="h-3.5 w-3.5 text-amber-500" />{folder.split('\\').join(' / ')}</div>
      <div className="ml-3">{children}</div>
    </div>
  );
}

function FieldItem({ label, icon, field, type, onPick }: { label: string; icon: ReactNode; field: FieldRef; type: ColType | 'measure'; onPick?: (f: FieldRef, type: ColType | 'measure') => void }) {
  return (
    <div draggable
      onDragStart={e => { e.dataTransfer.setData(DND, JSON.stringify({ field, type })); e.dataTransfer.effectAllowed = 'copy'; window.dispatchEvent(new CustomEvent(DRAG_EVENT, { detail: { field, type } })); }}
      onDragEnd={() => window.dispatchEvent(new CustomEvent(DRAG_EVENT, { detail: null }))}
      onClick={() => onPick?.(field, type)}
      className="group flex cursor-grab items-center gap-1.5 rounded px-1.5 py-[3px] text-xs text-slate-700 hover:bg-blue-50 active:cursor-grabbing"
      title={onPick ? 'Click to add, or drag to a well' : 'Drag to a well'}>
      {icon}
      <span className="flex-1 truncate">{label}</span>
      {onPick && <Plus className="h-3 w-3 text-slate-400 opacity-0 group-hover:opacity-100" />}
    </div>
  );
}

export interface WellProps {
  label: string;
  role: 'category' | 'value';
  fields: FieldRef[];
  onChange: (fields: FieldRef[]) => void;
  max?: number;
  hint?: string;
  allowMeasures?: boolean;
  /** more items for a field's menu (a PivotTable's Show Values As and date grouping) */
  extraMenu?: (i: number) => MenuItem[];
  /** what a field dropped or picked becomes (instead of the usual default) */
  makeField?: (f: FieldRef, type: ColType | 'measure') => FieldRef;
  /** the field being dragged fits best here: the well lights up */
  suggest?: boolean;
}

/** A field dragged out of a well: dropping it in another well moves it there. */
let moving: { well: string; remove: () => void } | null = null;

/** Power BI's names for the ways to summarise a column, by its type. */
const SUMMARIZE: Record<'number' | 'date' | 'text', [Agg, string][]> = {
  number: [['sum', 'Sum'], ['avg', 'Average'], ['min', 'Minimum'], ['max', 'Maximum'], ['countDistinct', 'Count (Distinct)'], ['count', 'Count'], ['stdev', 'Standard deviation'], ['var', 'Variance'], ['median', 'Median']],
  date: [['min', 'Earliest'], ['max', 'Latest'], ['countDistinct', 'Count (Distinct)'], ['count', 'Count']],
  text: [['first', 'First'], ['last', 'Last'], ['countDistinct', 'Count (Distinct)'], ['count', 'Count']],
};
const DAX_AGG: Record<string, Agg> = { SUM: 'sum', AVERAGE: 'avg', MIN: 'min', MAX: 'max', COUNT: 'count', COUNTA: 'count', DISTINCTCOUNT: 'countDistinct', MEDIAN: 'median' };

/** The column a simple measure adds up (Total Sales = SUM(Orders[Sales])), so it can be summarised another way. */
export function measureBase(model: Model, id: string): { table: string; column: string; agg: Agg } | null {
  const m = model.measure(id);
  const hit = m && /^\s*=?\s*(SUM|AVERAGE|MIN|MAX|COUNTA?|DISTINCTCOUNT|MEDIAN)\s*\(\s*(?:'([^']+)'|([A-Za-z_][\w ]*?))\s*\[([^\]]+)\]\s*\)\s*$/i.exec(m.formula);
  if (!hit) return null;
  const t = model.tableByName(hit[2] ?? hit[3]);
  const c = t && model.column(t.id, hit[4]);
  return t && c ? { table: t.id, column: c.ds.headers[c.idx], agg: DAX_AGG[hit[1].toUpperCase()] } : null;
}

/** A drop target listing fields, each with an options menu. */
export function FieldWell({ label, role, fields, onChange, max, hint, allowMeasures = role === 'value', extraMenu, makeField, suggest }: WellProps) {
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const [over, setOver] = useState(false);
  const [menu, setMenu] = useState<{ i: number; rect: AnchorRect } | null>(null);
  const [picker, setPicker] = useState<AnchorRect | null>(null);
  const [dragIdx, setDragIdx] = useState<number | null>(null);
  const wellId = useId();

  const add = (f: FieldRef, type: ColType | 'measure') => {
    if (type === 'measure' && !allowMeasures) { useStore.getState().toast('Measures can only go in value wells.', 'error'); return; }
    // a hierarchy or a field parameter keeps its link, so the visual can drill or switch
    const ref = makeField ? makeField(f, type) : type === 'measure' ? f : { ...defaultFieldFor(f.table!, f.column!, type, role), ...(f.hier ? { hier: f.hier } : {}), ...(f.param ? { param: f.param } : {}) };
    const next = max === 1 ? [ref] : [...fields, ref];
    onChange(max ? next.slice(-max) : next);
  };

  const itemMenu = (i: number): MenuItem[] => {
    const f = fields[i];
    const type = model.columnType(f);
    const items: MenuItem[] = [];
    if (role === 'value' && !f.measure) {
      items.push({ header: 'Summarize by' });
      for (const [a, name] of SUMMARIZE[type === 'number' ? 'number' : type === 'date' ? 'date' : 'text']) items.push({ label: name, checked: (f.agg ?? 'sum') === a, onClick: () => onChange(fields.map((x, j) => (j === i ? { ...x, agg: a, label: undefined } : x))) });
    }
    // a simple measure (SUM of a column) can be shown another way: the column, summarised as picked
    const base = role === 'value' && f.measure ? measureBase(model, f.measure) : null;
    if (base) {
      items.push({ header: `Summarize ${model.fieldLabel(f)} by` });
      const colType = model.columnType({ table: base.table, column: base.column });
      for (const [a, name] of SUMMARIZE[colType === 'number' ? 'number' : colType === 'date' ? 'date' : 'text']) {
        items.push({ label: name, checked: a === base.agg, onClick: () => { if (a !== base.agg) onChange(fields.map((x, j) => (j === i ? { table: base.table, column: base.column, agg: a, label: `${name} of ${base.column}` } : x))); } });
      }
    }
    const groups = model.wb.calcGroups?.filter(g => g.items.length) ?? [];
    if (role === 'value' && f.measure && groups.length) {
      // calculation groups: show this measure through an item such as YTD or YoY %
      items.push({ header: 'Show as' });
      items.push({ label: 'The measure itself', checked: !f.calcItem, onClick: () => onChange(fields.map((x, j) => (j === i ? { ...x, calcItem: undefined } : x))) });
      for (const g of groups) items.push({ label: g.name, submenu: g.items.map(it => ({ label: it.name, checked: f.calcItem === it.id, onClick: () => onChange(fields.map((x, j) => (j === i ? { ...x, calcItem: it.id } : x))) })) });
    }
    if (role === 'category' && type === 'date') {
      items.push({ header: 'Group dates by' });
      const levels: (DateLevel | undefined)[] = ['year', 'quarter', 'yearMonth', 'month', 'weekday', 'day'];
      for (const l of levels) items.push({ label: l ? LEVEL_LABEL[l] : 'Exact date', checked: f.dateLevel === l, onClick: () => onChange(fields.map((x, j) => (j === i ? { ...x, dateLevel: l } : x))) });
    }
    if (extraMenu) items.push(...extraMenu(i));
    items.push({ divider: true });
    items.push({ label: 'Rename for this visual…', onClick: async () => { const n = await askText('Display name', model.fieldLabel(f)); if (n !== null) onChange(fields.map((x, j) => (j === i ? { ...x, label: n.trim() || undefined } : x))); } });
    if (i > 0) items.push({ label: 'Move up', onClick: () => { const n = [...fields]; [n[i - 1], n[i]] = [n[i], n[i - 1]]; onChange(n); } });
    if (i < fields.length - 1) items.push({ label: 'Move down', onClick: () => { const n = [...fields]; [n[i + 1], n[i]] = [n[i], n[i + 1]]; onChange(n); } });
    items.push({ label: 'Remove', danger: true, onClick: () => onChange(fields.filter((_, j) => j !== i)) });
    return items;
  };

  return (
    <div className="mb-3">
      <div className="mb-1 flex items-center justify-between">
        <span className={cx('text-[11px] font-semibold uppercase tracking-wide', suggest ? 'text-blue-700' : 'text-slate-500')}>{label}{suggest && <span className="ml-1.5 rounded bg-blue-600 px-1 py-px text-[9px] font-bold normal-case tracking-normal text-white">Drop here</span>}</span>
        <button type="button" className="rounded p-0.5 text-slate-400 hover:bg-slate-100 hover:text-blue-600" title={`Add to ${label}`} onClick={e => { if (!closedJustNowBy(e.currentTarget)) setPicker(e.currentTarget.getBoundingClientRect()); }}><Plus className="h-3.5 w-3.5" /></button>
      </div>
      <div
        onDragOver={e => { if (e.dataTransfer.types.includes(DND) || dragIdx !== null) { e.preventDefault(); setOver(true); } }}
        onDragLeave={() => setOver(false)}
        onDrop={e => {
          setOver(false);
          const raw = e.dataTransfer.getData(DND);
          if (!raw) return;
          e.preventDefault();
          const { field, type, moved } = JSON.parse(raw);
          if (moved) {
            // a field from another well moves here (keeping how it is summarised where that fits)
            if (!moving || moving.well === wellId) return;
            const from = moving;
            if (type === 'measure' && !allowMeasures) { useStore.getState().toast('Measures can only go in value wells.', 'error'); return; }
            const ref: FieldRef = makeField ? makeField(field, type) : role === 'value' ? (field.measure || field.agg ? field : defaultFieldFor(field.table, field.column, type, 'value')) : { ...defaultFieldFor(field.table, field.column, type, 'category'), ...(field.dateLevel ? { dateLevel: field.dateLevel } : {}) };
            const next = max === 1 ? [ref] : [...fields, ref];
            onChange(max ? next.slice(-max) : next);
            from.remove();
            return;
          }
          add(field, type);
        }}
        className={cx('min-h-[34px] rounded-md border border-dashed p-1 transition-colors', over ? 'border-blue-500 bg-blue-50' : suggest ? 'border-2 border-blue-500 bg-blue-50/70 ring-2 ring-blue-200' : 'border-slate-300 bg-slate-50/60')}>
        {fields.length === 0 && <div className="px-1.5 py-1 text-[11px] text-slate-400">{hint ?? 'Drag fields here'}</div>}
        {fields.map((f, i) => {
          const t = f.measure ? 'measure' : model.columnType(f);
          const broken = f.measure ? !model.measure(f.measure) : !model.column(f.table ?? '', f.column ?? '');
          return (
            <div key={i} draggable
              onDragStart={e => {
                setDragIdx(i);
                // drag it to another well to move it there
                e.dataTransfer.setData(DND, JSON.stringify({ field: f, type: t ?? 'text', moved: true }));
                e.dataTransfer.effectAllowed = 'move';
                moving = { well: wellId, remove: () => onChange(fields.filter((_, j) => j !== i)) };
                window.dispatchEvent(new CustomEvent(DRAG_EVENT, { detail: { field: f, type: t ?? 'text' } }));
              }}
              onDragEnd={() => { setDragIdx(null); window.setTimeout(() => { moving = null; }, 0); window.dispatchEvent(new CustomEvent(DRAG_EVENT, { detail: null })); }}
              onDragOver={e => { if (dragIdx !== null && dragIdx !== i) e.preventDefault(); }}
              onDrop={e => { if (dragIdx === null) return; e.preventDefault(); e.stopPropagation(); const n = [...fields]; const [x] = n.splice(dragIdx, 1); n.splice(i, 0, x); onChange(n); setDragIdx(null); }}
              className={cx('mb-0.5 flex items-center gap-1 rounded border bg-white px-1 py-[3px] text-xs shadow-sm last:mb-0', broken ? 'border-red-300 text-red-700' : 'border-slate-200 text-slate-700')}>
              <GripVertical className="h-3 w-3 cursor-grab text-slate-300" />
              {typeIcon(t === null ? 'text' : t)}
              <button type="button" className="flex-1 truncate text-left" title={broken ? 'This field no longer exists' : 'Options'} onClick={e => { if (!closedJustNowBy(e.currentTarget)) setMenu({ i, rect: e.currentTarget.getBoundingClientRect() }); }}>
                {broken ? `${f.column ?? 'measure'} (missing)` : model.fieldLabel(f)}
              </button>
              <button type="button" className="rounded p-0.5 text-slate-400 hover:text-red-600" onClick={() => onChange(fields.filter((_, j) => j !== i))} aria-label="Remove"><X className="h-3 w-3" /></button>
            </div>
          );
        })}
      </div>
      {menu && <Popover anchor={menu.rect} onClose={() => setMenu(null)}><MenuList items={itemMenu(menu.i)} onClose={() => setMenu(null)} /></Popover>}
      {picker && (
        <Popover anchor={picker} onClose={() => setPicker(null)} align="end" className="w-64 p-2">
          <div className="h-72"><FieldList compact onPick={(f, t) => { add(f, t); setPicker(null); }} /></div>
        </Popover>
      )}
    </div>
  );
}
