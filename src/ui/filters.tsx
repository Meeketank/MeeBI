import { useMemo, useState } from 'react';
import { Filter, X, Plus } from 'lucide-react';
import { useStore } from '../store/store';
import type { VisualFilter, CondOp, FieldRef } from '../engine/types';
import { distinctValues } from '../engine/query';
import { COND_LABEL } from '../engine/model';
import { Popover, closedJustNowBy, Btn, TextInput, Select, cx, type AnchorRect } from './common';
import { FieldList, typeIcon, useFieldCatalog } from './fields';

const OPS: CondOp[] = ['eq', 'neq', 'gt', 'gte', 'lt', 'lte', 'between', 'contains', 'notContains', 'begins', 'ends', 'blank', 'notBlank'];

/** "Top 5 by Revenue" for a Top N filter. */
export function topNSummary(f: VisualFilter, fieldLabel: (f: FieldRef) => string): string {
  return f.topN ? `${f.topN.bottom ? 'Bottom' : 'Top'} ${f.topN.n} by ${fieldLabel(f.topN.by)}` : '';
}

/** A ranking field as a select value, and back. */
const byKey = (f?: FieldRef) => (!f ? '' : f.measure ? `m:${f.measure}` : `c:${f.table}:${f.agg ?? 'sum'}:${f.column}`);
const byField = (k: string): FieldRef | undefined => {
  if (k.startsWith('m:')) return { measure: k.slice(2) };
  const m = /^c:([^:]*):([^:]*):(.*)$/.exec(k);
  return m ? { table: m[1], column: m[3], agg: m[2] as FieldRef['agg'] } : undefined;
};

export function filterSummary(f: VisualFilter, labelOf: (k: string) => string, fieldLabel?: (f: FieldRef) => string): string {
  if (f.topN && !f.values) return fieldLabel ? topNSummary(f, fieldLabel) : `${f.topN.bottom ? 'Bottom' : 'Top'} ${f.topN.n}`;
  if (f.values) {
    if (!f.values.length) return 'none';
    const shown = f.values.slice(0, 3).map(labelOf).join(', ');
    return f.values.length > 3 ? `${shown} +${f.values.length - 3}` : shown;
  }
  if (f.op) return `${COND_LABEL[f.op]} ${f.op === 'between' ? `${f.value} to ${f.value2}` : f.op === 'blank' || f.op === 'notBlank' ? '' : f.value ?? ''}`.trim();
  return 'All';
}

export function FilterEditor({ filter, onChange, onClose, anchor }: { filter: VisualFilter; onChange: (f: VisualFilter) => void; onClose: () => void; anchor: AnchorRect }) {
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const values = useMemo(() => distinctValues(model, filter.field, [], 5000), [model, filter.field]);
  const catalog = useFieldCatalog();
  const [mode, setMode] = useState<'basic' | 'advanced' | 'topN'>(filter.topN ? 'topN' : filter.op ? 'advanced' : 'basic');
  const [n, setN] = useState(String(filter.topN?.n ?? 5));
  const [bottom, setBottom] = useState(!!filter.topN?.bottom);
  const byOptions = catalog.flatMap(t => [
    ...t.measures.map(m => ({ value: `m:${m.id}`, label: m.name })),
    ...t.columns.filter(c => c.type === 'number').map(c => ({ value: `c:${t.table.id}:sum:${c.name}`, label: `Sum of ${t.table.name}[${c.name}]` })),
    ...(t.columns[0] ? [{ value: `c:${t.table.id}:count:${t.columns[0].name}`, label: `Count of ${t.table.name} rows` }] : []),
  ]);
  const [by, setBy] = useState(byKey(filter.topN?.by) || byOptions[0]?.value || '');
  const [checked, setChecked] = useState<Set<string>>(new Set(filter.values ?? values.map(v => v.key)));
  const [q, setQ] = useState('');
  const [op, setOp] = useState<CondOp>(filter.op ?? 'gt');
  const [v1, setV1] = useState(filter.value ?? '');
  const [v2, setV2] = useState(filter.value2 ?? '');
  const shown = values.filter(v => v.label.toLowerCase().includes(q.toLowerCase()));
  const apply = () => {
    if (mode === 'topN') {
      const count = Math.round(Number(n)), f = byField(by);
      if (!(count > 0) || !f) { useStore.getState().toast('Pick how many items to show (1 or more) and the value to rank them by.', 'error'); return; }
      onChange({ field: filter.field, topN: { n: count, by: f, ...(bottom ? { bottom: true } : {}) } });
    } else if (mode === 'advanced') onChange({ field: filter.field, op, value: v1, value2: v2 });
    else onChange({ field: filter.field, values: checked.size === values.length ? undefined : [...checked] });
    onClose();
  };
  return (
    <Popover anchor={anchor} onClose={onClose} className="w-72 p-3 text-sm">
      <div className="mb-2 font-medium text-slate-800">{model.fieldLabel(filter.field)}</div>
      <div className="mb-2 flex rounded-md bg-slate-100 p-0.5 text-xs">
        {(['basic', 'advanced', 'topN'] as const).map(m => <button type="button" key={m} onClick={() => setMode(m)} className={cx('flex-1 rounded px-2 py-1', mode === m ? 'bg-white font-medium shadow-sm' : 'text-slate-600')} title={m === 'basic' ? 'Basic filtering' : m === 'advanced' ? 'Advanced filtering' : 'Top N'}>{m === 'basic' ? 'Basic' : m === 'advanced' ? 'Advanced' : 'Top N'}</button>)}
      </div>
      {mode === 'topN' ? (
        <div className="space-y-2 text-xs">
          <div className="flex gap-2">
            <Select value={bottom ? 'bottom' : 'top'} onChange={v => setBottom(v === 'bottom')} options={[{ value: 'top', label: 'Top' }, { value: 'bottom', label: 'Bottom' }]} />
            <TextInput type="number" min={1} value={n} onChange={e => setN(e.target.value)} aria-label="How many items" />
          </div>
          <div className="text-slate-500">By value</div>
          <Select value={by} onChange={setBy} options={byOptions.length ? byOptions : [{ value: '', label: 'No number fields or measures yet', disabled: true }]} />
          <p className="text-[11px] text-slate-500">Keeps the {bottom ? 'lowest' : 'highest'} {Number(n) > 0 ? Math.round(Number(n)) : 'N'} {model.fieldLabel(filter.field)} values, ranked under the other filters.</p>
        </div>
      ) : mode === 'basic' ? (
        <>
          <TextInput placeholder="Search" value={q} onChange={e => setQ(e.target.value)} autoFocus />
          <div className="mt-2 max-h-56 overflow-auto rounded border border-slate-200 p-1 text-xs">
            <label className="flex items-center gap-2 px-1 py-0.5 font-medium">
              <input type="checkbox" checked={shown.every(v => checked.has(v.key))} onChange={e => setChecked(prev => { const n = new Set(prev); shown.forEach(v => (e.target.checked ? n.add(v.key) : n.delete(v.key))); return n; })} />
              (Select all)
            </label>
            {shown.slice(0, 1000).map(v => (
              <label key={v.key} className="flex items-center gap-2 px-1 py-0.5">
                <input type="checkbox" checked={checked.has(v.key)} onChange={e => setChecked(prev => { const n = new Set(prev); if (e.target.checked) n.add(v.key); else n.delete(v.key); return n; })} />
                <span className="truncate">{v.label}</span>
              </label>
            ))}
          </div>
        </>
      ) : (
        <div className="space-y-2">
          <Select value={op} onChange={v => setOp(v as CondOp)} options={OPS.map(o => ({ value: o, label: COND_LABEL[o] }))} />
          {op !== 'blank' && op !== 'notBlank' && <TextInput value={v1} onChange={e => setV1(e.target.value)} placeholder="Value" />}
          {op === 'between' && <TextInput value={v2} onChange={e => setV2(e.target.value)} placeholder="and" />}
        </div>
      )}
      <div className="mt-3 flex justify-end gap-2">
        <Btn size="sm" onClick={onClose}>Cancel</Btn>
        <Btn size="sm" variant="primary" onClick={apply}>Apply</Btn>
      </div>
    </Popover>
  );
}

export function FilterWell({ label, filters, onChange, hint }: { label: string; filters: VisualFilter[]; onChange: (f: VisualFilter[]) => void; hint?: string }) {
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const [edit, setEdit] = useState<{ i: number; rect: AnchorRect } | null>(null);
  const [picker, setPicker] = useState<AnchorRect | null>(null);
  const labelCache = useMemo(() => new Map<string, string>(), []);
  const labelOf = (f: FieldRef) => (k: string) => {
    let l = labelCache.get(k);
    if (!l) { l = distinctValues(model, f).find(v => v.key === k)?.label ?? k.slice(1); labelCache.set(k, l); }
    return l;
  };
  return (
    <div className="mb-3">
      <div className="mb-1 flex items-center justify-between">
        <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">{label}</span>
        <button type="button" className="rounded p-0.5 text-slate-400 hover:bg-slate-100 hover:text-blue-600" title="Add filter" onClick={e => { if (!closedJustNowBy(e.currentTarget)) setPicker(e.currentTarget.getBoundingClientRect()); }}><Plus className="h-3.5 w-3.5" /></button>
      </div>
      <div
        onDragOver={e => { if (e.dataTransfer.types.includes('application/x-meebi-field')) e.preventDefault(); }}
        onDrop={e => {
          const raw = e.dataTransfer.getData('application/x-meebi-field');
          if (!raw) return;
          const { field, type } = JSON.parse(raw);
          if (type === 'measure') { useStore.getState().toast('Filter on columns; measures can be filtered with Top N in the visual settings.', 'info'); return; }
          onChange([...filters, { field }]);
        }}
        className="min-h-[34px] rounded-md border border-dashed border-slate-300 bg-slate-50/60 p-1">
        {filters.length === 0 && <div className="px-1.5 py-1 text-[11px] text-slate-400">{hint ?? 'Drag columns here to filter'}</div>}
        {filters.map((f, i) => (
          <div key={i} className="mb-0.5 flex items-center gap-1 rounded border border-slate-200 bg-white px-1.5 py-1 text-xs shadow-sm last:mb-0">
            <Filter className={cx('h-3 w-3', f.values || f.op || f.topN ? 'text-blue-600' : 'text-slate-300')} />
            <button type="button" className="flex-1 truncate text-left" onClick={e => setEdit({ i, rect: e.currentTarget.getBoundingClientRect() })}>
              <span className="font-medium">{model.fieldLabel(f.field)}</span>
              <span className="text-slate-500"> · {filterSummary(f, labelOf(f.field), x => model.fieldLabel(x))}</span>
            </button>
            <button type="button" className="rounded p-0.5 text-slate-400 hover:text-red-600" onClick={() => onChange(filters.filter((_, j) => j !== i))} aria-label="Remove"><X className="h-3 w-3" /></button>
          </div>
        ))}
      </div>
      {edit && <FilterEditor anchor={edit.rect} filter={filters[edit.i]} onClose={() => setEdit(null)} onChange={nf => onChange(filters.map((x, j) => (j === edit.i ? nf : x)))} />}
      {picker && (
        <Popover anchor={picker} onClose={() => setPicker(null)} align="end" className="w-64 p-2">
          <div className="h-72"><FieldList compact onPick={(f, t) => { if (t !== 'measure') onChange([...filters, { field: f }]); setPicker(null); }} /></div>
        </Popover>
      )}
    </div>
  );
}

export { typeIcon };
