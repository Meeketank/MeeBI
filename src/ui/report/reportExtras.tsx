// Report pieces for the data model extras: View as (see the report as a role), drilling down a
// hierarchy on a chart's axis, and the picker for a field parameter on a visual.

import { useMemo, useState, type ReactNode } from 'react';
import { ArrowUp, ArrowDownToLine, ArrowDown, ChevronsDown, Eye } from 'lucide-react';
import { useStore, type CrossFilter } from '../../store/store';
import { useViewAs, setViewAs } from '../../store/viewAs';
import { Btn, Menu, Modal, cx, type MenuItem } from '../common';
import { readRows } from '../../engine/rows';
import { formatValue } from '../../engine/format';
import { drillHierarchy, hierarchyById, paramsIn, pickedField, resolveParams } from '../../engine/modelExtras';
import { askText } from '../ask';
import type { Visual, VisualFilter } from '../../engine/types';
import { LEVEL_DRILL } from './visualData';

/** The View as button for the report toolbar. Shown when the model has roles. */
export function ViewAsButton() {
  const roles = useStore(s => s.wb.roles) ?? [];
  const view = useViewAs();
  if (!roles.length && !view.role) return null;
  const current = roles.find(r => r.id === view.role);
  const items: MenuItem[] = [
    { header: 'See the report as' },
    { label: 'Everyone (no role)', checked: !view.role, onClick: () => setViewAs() },
    ...roles.map(r => ({
      label: r.name, checked: view.role === r.id,
      onClick: async () => {
        // a role that filters by the viewer's email needs one to show
        const needsUser = Object.values(r.filters).some(f => /USERPRINCIPALNAME|USERNAME|USEROBJECTID/i.test(f));
        const user = needsUser ? (await askText('Whose email should the report use?', view.user ?? '')) ?? undefined : undefined;
        setViewAs(r.id, user || undefined);
      },
    })),
  ];
  return (
    <Menu align="end" trigger={() => (
      <Btn size="sm" variant={current ? 'primary' : 'secondary'} title="See the report the way a security role sees it" aria-label={current ? `Viewing as ${current.name}` : 'View as a role'}>
        <Eye className="h-3.5 w-3.5" /><span className="hidden lg:inline">{current ? `As ${current.name}${view.user ? ` (${view.user})` : ''}` : 'View as'}</span>
      </Btn>
    )} items={items} />
  );
}

/**
 * Field parameters and hierarchy drill for one visual: the visual to draw, the extra filters,
 * a click handler that drills when drill mode is on, and the header buttons.
 */
export function useVisualExtras(v: Visual, accent: string, muted: string) {
  const wb = useStore(s => s.wb);
  const [path, setPath] = useState<string[]>([]);
  const [mode, setMode] = useState(false);
  const params = useMemo(() => paramsIn(v, wb), [v, wb]);
  const cat = v.category[0];
  const hier = hierarchyById(wb, cat?.hier);
  const base = useMemo(() => resolveParams(v, wb), [v, wb]);
  const drilled = useMemo(() => (hier && cat ? drillHierarchy(wb, cat, path) : null), [wb, hier, cat, path]);
  // several fields on a chart's axis (Market, Region, Country): one level at a time, like Power BI
  const fields = !hier && LEVEL_DRILL.includes(v.type) && base.category.length > 1 && !base.category.some(f => f.dateLevel) ? base.category : null;
  const [lv, setLv] = useState<{ level: number; expand: boolean }>({ level: 0, expand: false });
  const level = fields ? Math.min(lv.level, fields.length - 1) : 0;
  const depth = fields ? Math.min(path.length, level) : 0;
  const visual: Visual = useMemo(() => {
    if (drilled) return { ...base, category: [drilled.category, ...base.category.slice(1)] };
    if (fields) return { ...base, category: lv.expand ? fields.slice(depth, level + 1) : [fields[level]] };
    return base;
  }, [base, drilled, fields, lv.expand, depth, level]);
  const filters: VisualFilter[] = drilled?.filters ?? (fields ? path.slice(0, depth).map((key, i) => ({ field: fields[i], values: [key] })) : []);
  const canDrill = (!!drilled && (drilled.more || path.length > 0)) || !!fields;
  const more = drilled ? drilled.more : !!fields && level < fields.length - 1;

  /** True when the click was a drill (drill mode on and a deeper level exists). */
  const onCross = (cf?: CrossFilter): boolean => {
    if (!mode || !more || !cf) return false;
    const key = cf.filters[cf.filters.length - 1]?.values[0];
    if (!key) return false;
    if (fields) {
      // an expanded axis carries every shown level's key: drill into all of them
      const keys = lv.expand ? cf.filters.map(f => f.values[0]).filter(Boolean) : [key];
      setPath(p => [...p.slice(0, depth), ...keys]);
      setLv({ level: level + 1, expand: false });
      return true;
    }
    setPath(p => [...p, key]);
    return true;
  };
  const up = () => {
    if (!fields) { setPath(p => p.slice(0, -1)); return; }
    if (level > depth) { setLv({ level: level - 1, expand: lv.expand && level - 1 > depth }); return; }
    setPath(p => p.slice(0, Math.max(0, depth - 1)));
    setLv({ level: Math.max(0, level - 1), expand: false });
  };
  const levelName = (i: number) => (fields ? useStore.getState().model.fieldLabel(fields[i]) : hier ? hier.levels[i] : '');
  const at = fields ? level : hier && drilled ? hier.levels.indexOf(drilled.category.column!) : 0;

  const controls: ReactNode = (
    <>
      {params.map(p => (
        <select key={p.id} aria-label={`${p.name}: field shown`} title={p.name} value={p.pick ?? 0} onMouseDown={e => e.stopPropagation()}
          onChange={e => useStore.getState().commit(`Show ${p.name}`, w => ({ ...w, fieldParams: (w.fieldParams ?? []).map(x => (x.id === p.id ? { ...x, pick: +e.target.value } : x)) }))}
          className="no-print h-6 max-w-[9rem] rounded border border-transparent bg-transparent text-[11px] hover:border-slate-300" style={{ color: accent }}>
          {p.fields.map((f, i) => <option key={i} value={i}>{useStore.getState().model.fieldLabel(f)}</option>)}
        </select>
      ))}
      {canDrill && (
        <span className="no-print flex items-center" onMouseDown={e => e.stopPropagation()}>
          {(path.length > 0 || (fields && level > 0)) && <button type="button" title={`Drill up to ${levelName(Math.max(0, at - 1))}`} aria-label="Drill up" onClick={up} className="rounded p-1 hover:bg-black/5" style={{ color: accent }}><ArrowUp className="h-3.5 w-3.5" /></button>}
          {more && <button type="button" aria-pressed={mode} aria-label="Drill down" title={mode ? `Drill mode on: click a data point to see its ${levelName(at + 1)}` : `Turn on drill down${hier ? ` (${hier.name})` : ''}`} onClick={() => setMode(m => !m)} className={cx('rounded p-1', mode ? 'bg-blue-500/15' : 'hover:bg-black/5')} style={{ color: mode ? accent : muted }}><ArrowDownToLine className="h-3.5 w-3.5" /></button>}
          {fields && more && <button type="button" aria-label="Go to the next level" title={`Go to the next level (${levelName(level + 1)})`} onClick={() => setLv({ level: level + 1, expand: false })} className="rounded p-1 hover:bg-black/5" style={{ color: muted }}><ArrowDown className="h-3.5 w-3.5" /></button>}
          {fields && more && <button type="button" aria-label="Expand all down one level" title={`Expand all down one level (${levelName(level + 1)} under ${levelName(level)})`} onClick={() => setLv({ level: level + 1, expand: true })} className="rounded p-1 hover:bg-black/5" style={{ color: muted }}><ChevronsDown className="h-3.5 w-3.5" /></button>}
        </span>
      )}
    </>
  );
  /** The picked field of a parameter, for titles. */
  return { visual, filters, onCross, controls, picked: params.map(pickedField) };
}

/**
 * Show as a table for one data point (Power BI's "data point table"): the rows of the data behind
 * it, every column of the table they come from, with the visual's filters applied.
 */
export function DataPointTable({ v, filters, label, onClose }: { v: Visual; filters: VisualFilter[]; label: string; onClose: () => void }) {
  const model = useStore(s => s.model);
  const data = useMemo(() => {
    const used = [...v.category, ...v.values, ...(v.secondary ?? [])];
    const tableId = used.map(f => f.table ?? (f.measure ? model.measure(f.measure)?.tableId : undefined)).find(Boolean);
    const ds = tableId ? model.dataset(tableId) : undefined;
    if (!tableId || !ds) return null;
    const fields = ds.headers.map(h => ({ table: tableId, column: h }));
    const set = readRows(model, fields, filters, 1000);
    return { headers: ds.headers, set, fields };
  }, [model, v, filters]);
  return (
    <Modal title={`Data behind ${label || 'this point'}`} onClose={onClose} width={900}>
      {!data || data.set.error ? <p className="text-sm text-slate-500">{data?.set.error ?? 'This visual has no table to show rows from.'}</p> : (
        <div className="max-h-[60vh] overflow-auto">
          <p className="mb-2 text-xs text-slate-500">{data.set.rows.length.toLocaleString()} row{data.set.rows.length === 1 ? '' : 's'}{data.set.rows.length >= 1000 ? ' (the first 1,000)' : ''}.</p>
          <table className="w-full text-xs">
            <thead className="sticky top-0 bg-white"><tr>{data.headers.map(h => <th key={h} className="whitespace-nowrap border-b px-2 py-1 text-left font-semibold">{h}</th>)}</tr></thead>
            <tbody>{data.set.rows.slice(0, 1000).map((_, i) => (
              <tr key={i} className="border-b border-slate-100">{data.set.cols.map((c, j) => { const x = c.values[i]; const f = model.fieldFormat(data.fields[j]); return <td key={j} className="whitespace-nowrap px-2 py-0.5">{x === null || x === undefined ? '' : c.type === 'date' || f ? formatValue(x, f ?? (c.type === 'date' ? 'dd-mm-yyyy' : 'General')).text : String(x)}</td>; })}</tr>
            ))}</tbody>
          </table>
        </div>
      )}
    </Modal>
  );
}
