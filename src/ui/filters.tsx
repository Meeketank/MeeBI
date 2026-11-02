import { useMemo, useState } from 'react';
import { Filter, X, Plus } from 'lucide-react';
import { useStore } from '../store/store';
import type { VisualFilter, CondOp, FieldRef } from '../engine/types';
import { distinctValues, isActiveFilter, runQuery } from '../engine/query';
import { COND_LABEL } from '../engine/model';
import { describeRelative, type RelativeDate } from '../engine/relativeDates';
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

const condText = (op: CondOp, value?: string, value2?: string) => `${COND_LABEL[op]} ${op === 'between' ? `${value} to ${value2}` : op === 'blank' || op === 'notBlank' ? '' : value ?? ''}`.trim();

export function filterSummary(f: VisualFilter, labelOf: (k: string) => string, fieldLabel?: (f: FieldRef) => string): string {
  if (f.topN && !f.values) return fieldLabel ? topNSummary(f, fieldLabel) : `${f.topN.bottom ? 'Bottom' : 'Top'} ${f.topN.n}`;
  if (f.rel && !f.values) return describeRelative(f.rel) + (f.rel.anchor === 'data' ? ' of the data' : '');
  if (f.values) {
    if (!f.values.length) return 'none';
    const shown = f.values.slice(0, 3).map(labelOf).join(', ');
    return f.values.length > 3 ? `${shown} +${f.values.length - 3}` : shown;
  }
  if (f.op) return condText(f.op, f.value, f.value2) + (f.and ? ` ${f.and.or ? 'or' : 'and'} ${condText(f.and.op, f.and.value, f.and.value2)}` : '');
  return 'All';
}

type Mode = 'basic' | 'advanced' | 'topN' | 'relative';
const MODE_LABEL: Record<Mode, string> = { basic: 'Basic filtering', advanced: 'Advanced filtering', topN: 'Top N', relative: 'Relative date filtering' };
const NUM_OPS: CondOp[] = ['gt', 'gte', 'lt', 'lte', 'eq', 'neq', 'between', 'blank', 'notBlank'];

export function FilterEditor({ filter, onChange, onClose, anchor }: { filter: VisualFilter; onChange: (f: VisualFilter) => void; onClose: () => void; anchor: AnchorRect }) {
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const isMeasure = !!(filter.field.measure || filter.field.agg);
  // a summarised column ("Sum of Sales") can also be filtered by its own values (Basic), like Power BI
  const raw: FieldRef | null = filter.field.measure ? null : { table: filter.field.table, column: filter.field.column, ...(filter.field.dateLevel ? { dateLevel: filter.field.dateLevel } : {}) };
  const isDate = !isMeasure && model.columnType(filter.field) === 'date';
  // every value (up to 100,000), so ticking boxes never drops values that were not listed
  const values = useMemo(() => (raw ? distinctValues(model, raw, [], 100_000) : []), [model, raw?.table, raw?.column, raw?.dateLevel]);
  // how many rows hold each value, shown beside it
  const counts = useMemo(() => {
    const m = new Map<string, number>();
    if (!raw?.table || !raw.column) return m;
    const res = runQuery(model, { category: [raw], values: [{ table: raw.table, column: raw.column, agg: 'count' }], filters: [], maxGroups: 5000 });
    for (const r of res.rows) { const k = r.keys[0]?.key; if (k !== undefined && typeof r.values[0] === 'number') m.set(k, r.values[0]); }
    return m;
  }, [model, raw?.table, raw?.column, raw?.dateLevel]);
  const catalog = useFieldCatalog();
  // Power BI's order: a value gets Advanced, Basic and Top N; a measure has no list of values to tick
  const modes: Mode[] = filter.field.measure ? ['advanced', 'topN'] : isMeasure ? ['advanced', 'basic', 'topN'] : ['basic', 'advanced', 'topN', ...(isDate ? ['relative' as const] : [])];
  const [mode, setMode] = useState<Mode>(filter.topN ? 'topN' : isMeasure ? 'advanced' : filter.rel ? 'relative' : filter.op ? 'advanced' : 'basic');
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
  const ops = isMeasure || model.columnType(filter.field) === 'number' || isDate ? NUM_OPS : OPS;
  const [op, setOp] = useState<CondOp>(filter.op ?? (isMeasure ? 'gt' : ops[0]));
  const [v1, setV1] = useState(filter.value ?? '');
  const [v2, setV2] = useState(filter.value2 ?? '');
  const [op2, setOp2] = useState<CondOp | ''>(filter.and?.op ?? '');
  const [w1, setW1] = useState(filter.and?.value ?? '');
  const [w2, setW2] = useState(filter.and?.value2 ?? '');
  const [or, setOr] = useState(!!filter.and?.or);
  const [rel, setRel] = useState<RelativeDate>(filter.rel ?? { when: 'last', n: 1, unit: 'year', anchor: 'today' });
  const shown = values.filter(v => v.label.toLowerCase().includes(q.toLowerCase()));
  const apply = () => {
    if (mode === 'topN') {
      const count = Math.round(Number(n)), f = isMeasure ? filter.field : byField(by);
      if (!(count > 0) || !f) { useStore.getState().toast('Pick how many items to show (1 or more) and the value to rank them by.', 'error'); return; }
      onChange({ field: filter.field, topN: { n: count, by: f, ...(bottom ? { bottom: true } : {}) } });
    } else if (mode === 'relative') onChange({ field: filter.field, rel });
    else if (mode === 'advanced') onChange({ field: filter.field, op, value: v1, value2: v2, ...(op2 ? { and: { op: op2, value: w1, value2: w2, ...(or ? { or: true } : {}) } } : {}) });
    else onChange({ field: isMeasure && raw ? raw : filter.field, values: checked.size === values.length ? undefined : [...checked] });
    onClose();
  };
  const sel = 'h-8 min-w-0 rounded-md border border-slate-300 bg-white px-1.5 text-xs focus:border-blue-500 focus:outline-none';
  const cond = (o: CondOp | '', setO: (x: CondOp) => void, a: string, setA: (x: string) => void, b: string, setB: (x: string) => void, none?: boolean) => (
    <div className="space-y-1.5">
      <select aria-label="Condition" className={cx(sel, 'w-full')} value={o} onChange={e => setO(e.target.value as CondOp)}>
        {none && <option value="">(no second condition)</option>}
        {ops.map(x => <option key={x} value={x}>{COND_LABEL[x]}</option>)}
      </select>
      {o && o !== 'blank' && o !== 'notBlank' && <TextInput value={a} onChange={e => setA(e.target.value)} placeholder={isDate ? 'A date, e.g. 2024-01-31' : 'Value'} />}
      {o === 'between' && <TextInput value={b} onChange={e => setB(e.target.value)} placeholder="and" />}
    </div>
  );
  return (
    <Popover anchor={anchor} onClose={onClose} className="w-72 p-3 text-sm">
      <div className="mb-2 font-medium text-slate-800">{model.fieldLabel(filter.field)}</div>
      <label className="mb-1 block text-xs text-slate-600" title="Basic filtering: tick the items to keep. Advanced filtering: keep items that meet one or two conditions. Top N: keep the highest or lowest items by a value.">Filter type</label>
      <select aria-label="Filter type" className="mb-2 h-8 w-full rounded-md border border-slate-300 bg-white px-1.5 text-xs focus:border-blue-500 focus:outline-none" value={mode} onChange={e => setMode(e.target.value as Mode)}>
        {modes.map(m => <option key={m} value={m}>{MODE_LABEL[m]}</option>)}
      </select>
      {mode === 'topN' ? (
        <div className="space-y-2 text-xs">
          <div className="text-slate-500">Show items</div>
          <div className="flex gap-2">
            <Select value={bottom ? 'bottom' : 'top'} onChange={v => setBottom(v === 'bottom')} options={[{ value: 'top', label: 'Top' }, { value: 'bottom', label: 'Bottom' }]} />
            <TextInput type="number" min={1} value={n} onChange={e => setN(e.target.value)} aria-label="How many items" />
          </div>
          {isMeasure ? (
            <p className="text-[11px] text-slate-500">Keeps the {Number(n) > 0 ? Math.round(Number(n)) : 'N'} items of the visual (for example products) with the {bottom ? 'lowest' : 'highest'} {model.fieldLabel(filter.field)}.</p>
          ) : (
            <>
              <div className="text-slate-500">By value</div>
              <Select value={by} onChange={setBy} options={byOptions.length ? byOptions : [{ value: '', label: 'No number fields or measures yet', disabled: true }]} />
              <p className="text-[11px] text-slate-500">Keeps the {bottom ? 'lowest' : 'highest'} {Number(n) > 0 ? Math.round(Number(n)) : 'N'} {model.fieldLabel(filter.field)} values, ranked under the other filters.</p>
            </>
          )}
        </div>
      ) : mode === 'relative' ? (
        <div className="space-y-2 text-xs">
          <div className="flex flex-wrap gap-1 pb-1">
            <button type="button" onClick={() => setRel({ when: 'last', n: 7, unit: 'day', anchor: 'today' })} className="rounded bg-slate-100 hover:bg-slate-200 px-1.5 py-0.5 text-[11px] text-slate-700">Last 7 days</button>
            <button type="button" onClick={() => setRel({ when: 'last', n: 30, unit: 'day', anchor: 'today' })} className="rounded bg-slate-100 hover:bg-slate-200 px-1.5 py-0.5 text-[11px] text-slate-700">Last 30 days</button>
            <button type="button" onClick={() => setRel({ when: 'this', n: 1, unit: 'month', anchor: 'today' })} className="rounded bg-slate-100 hover:bg-slate-200 px-1.5 py-0.5 text-[11px] text-slate-700">This month</button>
            <button type="button" onClick={() => setRel({ when: 'last', n: 1, unit: 'month', anchor: 'today' })} className="rounded bg-slate-100 hover:bg-slate-200 px-1.5 py-0.5 text-[11px] text-slate-700">Last month</button>
            <button type="button" onClick={() => setRel({ when: 'this', n: 1, unit: 'year', anchor: 'today' })} className="rounded bg-slate-100 hover:bg-slate-200 px-1.5 py-0.5 text-[11px] text-slate-700">This year</button>
          </div>
          <div className="text-slate-500">Show items when the value is in the</div>
          <div className="flex items-center gap-1.5">
            <select aria-label="Last, this or next" className={sel} value={rel.when} onChange={e => setRel({ ...rel, when: e.target.value as RelativeDate['when'] })}>
              <option value="last">Last</option><option value="this">This</option><option value="next">Next</option>
            </select>
            {rel.when !== 'this' && <input aria-label="How many" type="number" min={1} className={cx(sel, 'w-14 tabular-nums')} value={rel.n} onChange={e => setRel({ ...rel, n: Math.max(1, +e.target.value || 1) })} />}
            <select aria-label="Unit" className={sel} value={rel.unit} onChange={e => setRel({ ...rel, unit: e.target.value as RelativeDate['unit'] })}>
              {(['day', 'week', 'month', 'year'] as const).map(u => <option key={u} value={u}>{u[0].toUpperCase() + u.slice(1) + (rel.when === 'this' || rel.n === 1 ? '' : 's')}</option>)}
            </select>
          </div>
          <label className="flex items-center gap-1.5 text-[11px] text-slate-500">
            <input type="checkbox" checked={rel.anchor === 'data'} onChange={e => setRel({ ...rel, anchor: e.target.checked ? 'data' : 'today' })} />
            Count from the latest date in the data instead of today
          </label>
        </div>
      ) : mode === 'basic' ? (
        <>
          <TextInput placeholder="Search" value={q} onChange={e => setQ(e.target.value)} autoFocus />
          <div className="mt-2 max-h-56 overflow-auto rounded border border-slate-200 p-1 text-xs">
            <label className="flex items-center gap-2 px-1 py-0.5 font-medium">
              <input type="checkbox" checked={shown.every(v => checked.has(v.key))} onChange={e => setChecked(prev => { const n = new Set(prev); shown.forEach(v => (e.target.checked ? n.add(v.key) : n.delete(v.key))); return n; })} />
              (Select all)
            </label>
            {shown.length > 1000 && <div className="px-1 py-0.5 text-amber-700" role="note">{(shown.length - 1000).toLocaleString()} more values are not listed: type in Search to find them.</div>}
            {shown.slice(0, 1000).map(v => (
              <label key={v.key} className="flex items-center gap-2 px-1 py-0.5">
                <input type="checkbox" checked={checked.has(v.key)} onChange={e => setChecked(prev => { const n = new Set(prev); if (e.target.checked) n.add(v.key); else n.delete(v.key); return n; })} />
                <span className="flex-1 truncate">{v.label}</span>
                {counts.has(v.key) && <span className="tabular-nums text-slate-400">{counts.get(v.key)!.toLocaleString()}</span>}
              </label>
            ))}
          </div>
        </>
      ) : (
        <div className="space-y-2 text-xs">
          <div className="text-slate-500">Show items when the value</div>
          {cond(op, setOp, v1, setV1, v2, setV2)}
          <div className="flex gap-3 text-slate-600">
            <label className="flex items-center gap-1"><input type="radio" checked={!or} onChange={() => setOr(false)} />And</label>
            <label className="flex items-center gap-1"><input type="radio" checked={or} onChange={() => setOr(true)} />Or</label>
          </div>
          {cond(op2, x => setOp2(x), w1, setW1, w2, setW2, true)}
          {isMeasure && <p className="text-[11px] text-slate-500">Worked out for each item of the visual (for example each city), then the items that pass are kept.</p>}
        </div>
      )}
      <div className="mt-3 flex justify-end gap-2">
        <Btn size="sm" onClick={onClose}>Cancel</Btn>
        <Btn size="sm" variant="primary" onClick={apply}>Apply filter</Btn>
      </div>
    </Popover>
  );
}

/**
 * A list of filters. `allowMeasures` lets a measure filter the items of a visual by their value;
 * `suggested` are the visual's own fields, listed (as Power BI does) so they can be filtered in one click.
 */
export function FilterWell({ label, filters, onChange, hint, allowMeasures, suggested }: { label: string; filters: VisualFilter[]; onChange: (f: VisualFilter[]) => void; hint?: string; allowMeasures?: boolean; suggested?: FieldRef[] }) {
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const [edit, setEdit] = useState<{ filter: VisualFilter; i: number | null; rect: AnchorRect } | null>(null);
  const [picker, setPicker] = useState<AnchorRect | null>(null);
  const [over, setOver] = useState(false);
  const labelCache = useMemo(() => new Map<string, string>(), []);
  const labelOf = (f: FieldRef) => (k: string) => {
    let l = labelCache.get(k);
    if (!l) { l = distinctValues(model, f).find(v => v.key === k)?.label ?? k.slice(1); labelCache.set(k, l); }
    return l;
  };
  // a new filter opens straight away, so it is clear what to do next
  const addField = (field: FieldRef, type: string, rect: AnchorRect) => {
    if (type === 'measure' && !allowMeasures) { useStore.getState().toast('Measures filter a visual: add them in the visual\'s own filters (for example Total Sales greater than 1000).', 'info'); return; }
    // a summarised value of the visual (Sum of Sales) filters by that value; a column dropped from the list filters rows
    const plain: FieldRef = field.measure ? { measure: field.measure } : field.agg ? { table: field.table, column: field.column, agg: field.agg } : { table: field.table, column: field.column };
    setEdit({ filter: { field: plain }, i: null, rect });
  };
  const sameField = (a: FieldRef, b: FieldRef) => (a.measure ? a.measure === b.measure : a.table === b.table && a.column === b.column && !a.agg === !b.agg);
  const extra = (suggested ?? []).filter((f, i, all) => !filters.some(x => sameField(x.field, f)) && all.findIndex(y => sameField(y, f)) === i);
  return (
    <div className="mb-3">
      <div className="mb-1 flex items-center justify-between">
        <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">{label}</span>
        <button type="button" className="rounded p-0.5 text-slate-400 hover:bg-slate-100 hover:text-blue-600" title="Add filter" onClick={e => { if (!closedJustNowBy(e.currentTarget)) setPicker(e.currentTarget.getBoundingClientRect()); }}><Plus className="h-3.5 w-3.5" /></button>
      </div>
      <div
        onDragOver={e => { if (e.dataTransfer.types.includes('application/x-meebi-field')) { e.preventDefault(); setOver(true); } }}
        onDragLeave={() => setOver(false)}
        onDrop={e => {
          setOver(false);
          const raw = e.dataTransfer.getData('application/x-meebi-field');
          if (!raw) return;
          e.preventDefault();
          const { field, type } = JSON.parse(raw);
          addField(field, type, (e.currentTarget as HTMLElement).getBoundingClientRect());
        }}
        className={cx('min-h-[34px] rounded-md border border-dashed p-1 transition-colors', over ? 'border-blue-500 bg-blue-50' : 'border-slate-300 bg-slate-50/60')}>
        {filters.length === 0 && !extra.length && <div className="px-1.5 py-1 text-[11px] text-slate-400">{hint ?? 'Drag fields here, or click + to filter'}</div>}
        {filters.map((f, i) => (
          <div key={i} className="mb-0.5 flex items-center gap-1 rounded border border-slate-200 bg-white px-1.5 py-1 text-xs shadow-sm last:mb-0">
            <Filter className={cx('h-3 w-3', isActiveFilter(f) ? 'text-blue-600' : 'text-slate-300')} />
            <button type="button" className="flex-1 truncate text-left" onClick={e => setEdit({ filter: f, i, rect: e.currentTarget.getBoundingClientRect() })}>
              <span className="font-medium">{model.fieldLabel(f.field)}</span>
              <span className="text-slate-500"> · {filterSummary(f, labelOf(f.field), x => model.fieldLabel(x))}</span>
            </button>
            <button type="button" className="rounded p-0.5 text-slate-400 hover:text-red-600" onClick={() => onChange(filters.filter((_, j) => j !== i))} aria-label="Remove"><X className="h-3 w-3" /></button>
          </div>
        ))}
        {extra.map((f, i) => (
          <button key={`s${i}`} type="button" title="Click to filter" onClick={e => addField(f, f.measure || f.agg ? 'measure' : 'column', e.currentTarget.getBoundingClientRect())}
            className="mb-0.5 flex w-full items-center gap-1 rounded border border-slate-200 bg-white/60 px-1.5 py-1 text-left text-xs last:mb-0 hover:border-blue-300">
            <Filter className="h-3 w-3 text-slate-300" />
            <span className="flex-1 truncate"><span className="font-medium">{model.fieldLabel(f.measure ? { measure: f.measure } : { table: f.table, column: f.column, agg: f.agg })}</span><span className="text-slate-400"> · {f.measure || f.agg ? 'any value' : 'All'}</span></span>
          </button>
        ))}
      </div>
      {edit && <FilterEditor anchor={edit.rect} filter={edit.filter} onClose={() => setEdit(null)} onChange={nf => onChange(edit.i === null ? [...filters, nf] : filters.map((x, j) => (j === edit.i ? nf : x)))} />}
      {picker && (
        <Popover anchor={picker} onClose={() => setPicker(null)} align="end" className="w-64 p-2">
          <div className="h-72"><FieldList compact onPick={(f, t) => { const r = picker; setPicker(null); addField(f, t, r); }} /></div>
        </Popover>
      )}
    </div>
  );
}

export { typeIcon };
