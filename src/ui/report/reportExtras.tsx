// Report pieces for the data model extras: View as (see the report as a role), drilling down a
// hierarchy on a chart's axis, and the picker for a field parameter on a visual.

import { useMemo, useState, type ReactNode } from 'react';
import { ArrowUp, ArrowDownToLine, Eye } from 'lucide-react';
import { useStore, type CrossFilter } from '../../store/store';
import { useViewAs, setViewAs } from '../../store/viewAs';
import { Btn, Menu, cx, type MenuItem } from '../common';
import { drillHierarchy, hierarchyById, paramsIn, pickedField, resolveParams } from '../../engine/modelExtras';
import { askText } from '../ask';
import type { Visual, VisualFilter } from '../../engine/types';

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
  const visual: Visual = useMemo(() => (drilled ? { ...base, category: [drilled.category, ...base.category.slice(1)] } : base), [base, drilled]);
  const filters: VisualFilter[] = drilled?.filters ?? [];
  const canDrill = !!drilled && (drilled.more || path.length > 0);

  /** True when the click was a drill (drill mode on and a deeper level exists). */
  const onCross = (cf?: CrossFilter): boolean => {
    if (!mode || !drilled?.more || !cf) return false;
    const key = cf.filters[cf.filters.length - 1]?.values[0];
    if (!key) return false;
    setPath(p => [...p, key]);
    return true;
  };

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
          {path.length > 0 && <button type="button" title={`Up to ${hier!.levels[Math.max(0, hier!.levels.indexOf(drilled!.category.column!) - 1)]}`} aria-label="Drill up" onClick={() => setPath(p => p.slice(0, -1))} className="rounded p-1 hover:bg-black/5" style={{ color: accent }}><ArrowUp className="h-3.5 w-3.5" /></button>}
          {drilled!.more && <button type="button" aria-pressed={mode} aria-label="Drill down the hierarchy" title={mode ? `Drill mode on: click a bar to see its ${hier!.levels[hier!.levels.indexOf(drilled!.category.column!) + 1]}` : `Turn on drill down (${hier!.name})`} onClick={() => setMode(m => !m)} className={cx('rounded p-1', mode ? 'bg-blue-500/15' : 'hover:bg-black/5')} style={{ color: mode ? accent : muted }}><ArrowDownToLine className="h-3.5 w-3.5" /></button>}
        </span>
      )}
    </>
  );
  /** The picked field of a parameter, for titles. */
  return { visual, filters, onCross, controls, picked: params.map(pickedField) };
}
