// Data model > Model extras: hierarchies, roles (row-level security) with View as, field
// parameters, perspectives and calculated tables. Each list can be added to here or in plain
// English; adding goes through wb.model so both ways behave the same.

import { useState, type ReactNode } from 'react';
import { Trash2, Wand2, Eye, RefreshCw } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, cx } from '../common';
import { modelApi } from '../../macros/extras-api';
import { describeRoleFilter, suggestHierarchies } from '../../engine/modelExtras';
import { useViewAs, setViewAs } from '../../store/viewAs';
import type { Workbook } from '../../engine/types';

type Tab = 'hierarchies' | 'roles' | 'params' | 'perspectives' | 'calc';
const TABS: [Tab, string][] = [['hierarchies', 'Hierarchies'], ['roles', 'Roles'], ['params', 'Field parameters'], ['perspectives', 'Perspectives'], ['calc', 'Calculated tables']];

const list = (s: string) => s.split(/\s*,\s*/).map(x => x.trim()).filter(Boolean);
/** Run a wb.model call and show what went wrong in words. */
function attempt(fn: () => unknown): boolean {
  try { fn(); return true; } catch (e) { useStore.getState().toast((e as Error).message, 'error'); return false; }
}
const remove = (label: string, fn: (wb: Workbook) => Workbook) => useStore.getState().commit(label, fn);

function Row({ title, sub, onDelete, children }: { title: string; sub?: string; onDelete: () => void; children?: ReactNode }) {
  return (
    <li className="flex items-center gap-2 px-3 py-2 text-sm">
      <div className="min-w-0 flex-1"><div className="font-medium text-slate-800">{title}</div>{sub && <div className="truncate text-xs text-slate-500">{sub}</div>}</div>
      {children}
      <Btn size="sm" variant="ghost" aria-label={`Delete ${title}`} title="Delete" onClick={onDelete}><Trash2 className="h-3.5 w-3.5" /></Btn>
    </li>
  );
}

function AddLine({ fields, onAdd, button = 'Add' }: { fields: { label: string; placeholder: string; wide?: boolean }[]; onAdd: (values: string[]) => boolean; button?: string }) {
  const [vals, setVals] = useState(fields.map(() => ''));
  return (
    <form className="mt-3 flex flex-wrap items-end gap-2" onSubmit={e => { e.preventDefault(); if (onAdd(vals)) setVals(fields.map(() => '')); }}>
      {fields.map((f, i) => (
        <label key={f.label} className={cx('flex flex-col text-xs text-slate-500', f.wide ? 'min-w-[240px] flex-1' : 'w-40')}>{f.label}
          <input value={vals[i]} onChange={e => setVals(v => v.map((x, j) => (j === i ? e.target.value : x)))} placeholder={f.placeholder} className="mt-0.5 h-8 rounded-md border border-slate-300 px-2 text-sm text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/40" />
        </label>
      ))}
      <Btn type="submit" variant="primary" size="sm">{button}</Btn>
    </form>
  );
}

export function ModelExtrasDialog({ onClose }: { onClose: () => void }) {
  const [tab, setTab] = useState<Tab>('hierarchies');
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const view = useViewAs();
  const api = modelApi();
  const tname = (id: string) => wb.tables.find(t => t.id === id)?.name ?? '?';
  const fname = (f: { measure?: string; table?: string; column?: string }) => model.fieldLabel(f);
  const firstTable = wb.tables[0]?.name ?? 'Table';

  return (
    <Modal title="Model extras" onClose={onClose} width={760}>
      <div role="tablist" aria-label="Model extras" className="mb-3 flex flex-wrap gap-1 border-b border-slate-200">
        {TABS.map(([id, label]) => (
          <button key={id} type="button" role="tab" aria-selected={tab === id} onClick={() => setTab(id)}
            className={cx('rounded-t-md px-3 py-1.5 text-sm', tab === id ? 'border-b-2 border-blue-600 font-semibold text-blue-700' : 'text-slate-600 hover:bg-slate-100')}>{label}</button>
        ))}
      </div>
      {!wb.tables.length && <p className="text-sm text-slate-500">Make a table first (Insert, Table). These all work on tables in the data model.</p>}

      {wb.tables.length > 0 && tab === 'hierarchies' && (
        <section role="tabpanel" aria-label="Hierarchies">
          <p className="mb-2 text-xs text-slate-500">A drill path through columns of one table. Drag it onto a chart axis, then click a bar to go down a level.</p>
          <ul className="divide-y divide-slate-100 rounded-md border border-slate-200">
            {(wb.hierarchies ?? []).map(h => <Row key={h.id} title={h.name} sub={`${tname(h.tableId)}: ${h.levels.join(', then ')}`} onDelete={() => remove('Delete hierarchy', w => ({ ...w, hierarchies: (w.hierarchies ?? []).filter(x => x.id !== h.id) }))} />)}
            {!wb.hierarchies?.length && <li className="px-3 py-3 text-sm text-slate-500">None yet.</li>}
          </ul>
          <div className="mt-2"><Btn size="sm" disabled={!suggestHierarchies(model).length} onClick={() => attempt(() => api.findHierarchies())}><Wand2 className="h-3.5 w-3.5" />Find them in the data</Btn></div>
          <AddLine fields={[{ label: 'Name', placeholder: 'Geography' }, { label: 'Levels, top first', placeholder: 'Region, Country, City', wide: true }]}
            onAdd={([n, l]) => attempt(() => api.addHierarchy(n, undefined, list(l)))} />
        </section>
      )}

      {wb.tables.length > 0 && tab === 'roles' && (
        <section role="tabpanel" aria-label="Roles">
          <p className="mb-2 text-xs text-slate-500">A role sees only the rows its filter keeps, in every measure, visual and pivot. Use USERPRINCIPALNAME() in a filter to show each person their own rows.</p>
          <ul className="divide-y divide-slate-100 rounded-md border border-slate-200">
            {(wb.roles ?? []).map(r => (
              <Row key={r.id} title={r.name} sub={Object.entries(r.filters).map(([t, f]) => `${tname(t)}: ${describeRoleFilter(f)}`).join('; ')}
                onDelete={() => { if (view.role === r.id) setViewAs(); remove('Delete role', w => ({ ...w, roles: (w.roles ?? []).filter(x => x.id !== r.id) })); }}>
                <Btn size="sm" variant={view.role === r.id ? 'primary' : 'secondary'} onClick={() => (view.role === r.id ? setViewAs() : setViewAs(r.id))}><Eye className="h-3.5 w-3.5" />{view.role === r.id ? 'Viewing' : 'View as'}</Btn>
              </Row>
            ))}
            {!wb.roles?.length && <li className="px-3 py-3 text-sm text-slate-500">None yet.</li>}
          </ul>
          <AddLine fields={[{ label: 'Role name', placeholder: 'North team' }, { label: 'DAX filter', placeholder: `${firstTable}[Region] = "North"`, wide: true }]}
            onAdd={([n, f]) => attempt(() => api.addRole(n, '', '', f))} />
        </section>
      )}

      {wb.tables.length > 0 && tab === 'params' && (
        <section role="tabpanel" aria-label="Field parameters">
          <p className="mb-2 text-xs text-slate-500">Fields a viewer can switch between on a chart. Drag the parameter onto a visual; a picker appears on it.</p>
          <ul className="divide-y divide-slate-100 rounded-md border border-slate-200">
            {(wb.fieldParams ?? []).map(p => (
              <Row key={p.id} title={p.name} sub={p.fields.map(fname).join(', ')} onDelete={() => remove('Delete field parameter', w => ({ ...w, fieldParams: (w.fieldParams ?? []).filter(x => x.id !== p.id) }))}>
                <select aria-label={`Field shown by ${p.name}`} value={p.pick ?? 0} onChange={e => remove(`Show ${fname(p.fields[+e.target.value])}`, w => ({ ...w, fieldParams: (w.fieldParams ?? []).map(x => (x.id === p.id ? { ...x, pick: +e.target.value } : x)) }))}
                  className="h-7 rounded border border-slate-300 text-xs">{p.fields.map((f, i) => <option key={i} value={i}>{fname(f)}</option>)}</select>
              </Row>
            ))}
            {!wb.fieldParams?.length && <li className="px-3 py-3 text-sm text-slate-500">None yet.</li>}
          </ul>
          <AddLine fields={[{ label: 'Name', placeholder: 'Breakdown' }, { label: 'Columns or measures', placeholder: 'Region, Product, Customer', wide: true }]}
            onAdd={([n, f]) => attempt(() => api.addFieldParameter(n, list(f)))} />
        </section>
      )}

      {wb.tables.length > 0 && tab === 'perspectives' && (
        <section role="tabpanel" aria-label="Perspectives">
          <p className="mb-2 text-xs text-slate-500">The part of the model a group needs. Pick a perspective above the field list in Analytics to see only its tables.</p>
          <ul className="divide-y divide-slate-100 rounded-md border border-slate-200">
            {(wb.perspectives ?? []).map(p => <Row key={p.id} title={p.name} sub={p.tables.map(tname).join(', ')} onDelete={() => remove('Delete perspective', w => ({ ...w, perspectives: (w.perspectives ?? []).filter(x => x.id !== p.id) }))} />)}
            {!wb.perspectives?.length && <li className="px-3 py-3 text-sm text-slate-500">None yet.</li>}
          </ul>
          <AddLine fields={[{ label: 'Name', placeholder: 'Sales team' }, { label: 'Tables', placeholder: wb.tables.slice(0, 2).map(t => t.name).join(', '), wide: true }]}
            onAdd={([n, t]) => attempt(() => api.addPerspective(n, list(t)))} />
        </section>
      )}

      {wb.tables.length > 0 && tab === 'calc' && (
        <section role="tabpanel" aria-label="Calculated tables">
          <p className="mb-2 text-xs text-slate-500">A DAX table formula written to its own sheet, so it can be related, pivoted and charted. Work them out again after the data changes.</p>
          <ul className="divide-y divide-slate-100 rounded-md border border-slate-200">
            {(wb.calcTables ?? []).map(c => <Row key={c.id} title={c.name} sub={c.dax} onDelete={() => remove('Forget calculated table', w => ({ ...w, calcTables: (w.calcTables ?? []).filter(x => x.id !== c.id), tables: w.tables.map(t => (t.calcTable === c.id ? { ...t, calcTable: undefined } : t)) }))} />)}
            {!wb.calcTables?.length && <li className="px-3 py-3 text-sm text-slate-500">None yet.</li>}
          </ul>
          {!!wb.calcTables?.length && <div className="mt-2"><Btn size="sm" onClick={() => attempt(() => { const n = api.refreshCalcTables(); useStore.getState().toast(`Worked out ${n} calculated table${n === 1 ? '' : 's'} again.`, 'success'); })}><RefreshCw className="h-3.5 w-3.5" />Work them out again</Btn></div>}
          <AddLine fields={[{ label: 'Name', placeholder: 'Top customers' }, { label: 'DAX table formula', placeholder: `SUMMARIZECOLUMNS(${firstTable}[Region], "Rows", COUNTROWS(${firstTable}))`, wide: true }]}
            onAdd={([n, d]) => attempt(() => api.addCalcTable(n, d))} button="Make table" />
        </section>
      )}
    </Modal>
  );
}
