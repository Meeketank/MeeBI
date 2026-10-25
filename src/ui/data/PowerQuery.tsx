import { useMemo, useState } from 'react';
import { Plus, X } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, Select, TextInput, Field, Checkbox, cx } from '../common';
import { groupBy, unpivot, merge, append, type JoinKind, type Grid } from '../../engine/transform';
import { AGG_LABEL } from '../../engine/model';
import type { Agg, Raw } from '../../engine/types';
import { formatValue } from '../../engine/format';
import { openBlankMQuery } from './queryRuntime';

type Op = 'group' | 'unpivot' | 'merge' | 'append';

export function PowerQueryDialog({ onClose, initialTable }: { onClose: () => void; initialTable?: string }) {
  const tables = useStore(s => s.wb.tables);
  const model = useStore(s => s.model);
  const [op, setOp] = useState<Op>('group');
  const [tid, setTid] = useState(initialTable ?? tables[0]?.id ?? '');
  const ds = tid ? model.dataset(tid) : null;
  const headers = ds?.headers ?? [];
  const opt = (hs: string[]) => hs.map(h => ({ value: h, label: h }));

  // group by
  const [keys, setKeys] = useState<string[]>([]);
  const [aggs, setAggs] = useState<{ column: string; agg: Agg }[]>([]);
  // unpivot
  const [keep, setKeep] = useState<string[]>([]);
  // merge
  const [rid, setRid] = useState('');
  const [lk, setLk] = useState(''), [rk, setRk] = useState('');
  const [kind, setKind] = useState<JoinKind>('left');
  const [rcols, setRcols] = useState<string[]>([]);
  // append
  const [others, setOthers] = useState<string[]>([]);
  const rds = rid ? model.dataset(rid) : null;
  const [name, setName] = useState('');

  const result: Grid | null = useMemo(() => {
    if (!ds) return null;
    try {
      if (op === 'group') return keys.length || aggs.length ? groupBy(ds, keys, aggs) : null;
      if (op === 'unpivot') return keep.length && keep.length < headers.length ? unpivot(ds, keep) : null;
      if (op === 'merge') return rds && lk && rk ? merge(ds, rds, lk, rk, kind, rcols) : null;
      if (op === 'append') return others.length ? append([ds, ...others.map(o => model.dataset(o)!).filter(Boolean)]) : null;
    } catch { return null; }
    return null;
  }, [ds, rds, op, keys, aggs, keep, lk, rk, kind, rcols, others, model, headers.length]);

  const create = () => {
    if (!result || !ds) return;
    const formats: Record<string, string | undefined> = {};
    ds.headers.forEach((h, i) => { formats[h.toLowerCase()] = ds.formats[i]; });
    rds?.headers.forEach((h, i) => { formats[h.toLowerCase()] ??= rds.formats[i]; });
    const t = useStore.getState().createTableFromGrid(name.trim() || `${ds.table.name}_${op}`, result, formats);
    if (t) { useStore.getState().toast(`Created table ${t.name} with ${result.length - 1} rows.`, 'success'); onClose(); useStore.getState().setView('sheet'); }
  };

  const toggle = (arr: string[], v: string, set: (a: string[]) => void) => set(arr.includes(v) ? arr.filter(x => x !== v) : [...arr, v]);
  const chips = (all: string[], sel: string[], set: (a: string[]) => void) => (
    <div className="flex flex-wrap gap-1">{all.map(h => <button type="button" key={h} onClick={() => toggle(sel, h, set)} className={cx('rounded-full border px-2.5 py-0.5 text-xs', sel.includes(h) ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-300 text-slate-700 hover:bg-slate-50')}>{h}</button>)}</div>
  );

  return (
    <Modal title="Transform data" onClose={onClose} width={900}
      footer={<><Btn variant="ghost" onClick={() => { const name = ds?.table.name; onClose(); setTimeout(() => openBlankMQuery(name), 0); }} title="Write or paste Power Query M for this table">Advanced Editor (M)</Btn><span className="mr-auto self-center text-xs text-slate-500">{result ? `${result.length - 1} rows × ${result[0].length} columns` : 'Configure the step to see a preview.'}</span><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!result} onClick={create}>Create new table</Btn></>}>
      <div className="mb-4 flex flex-wrap gap-1 rounded-lg bg-slate-100 p-1 text-sm">
        {([['group', 'Group by'], ['unpivot', 'Unpivot columns'], ['merge', 'Merge (join) tables'], ['append', 'Append tables']] as const).map(([id, label]) => (
          <button type="button" key={id} onClick={() => setOp(id)} className={cx('flex-1 rounded-md px-3 py-1.5', op === id ? 'bg-white font-medium shadow-sm' : 'text-slate-600')}>{label}</button>
        ))}
      </div>
      <div className="grid gap-4 md:grid-cols-[320px_1fr]">
        <div className="space-y-3">
          <Field label="Source table"><Select value={tid} onChange={v => { setTid(v); setKeys([]); setAggs([]); setKeep([]); setLk(''); }} options={tables.map(t => ({ value: t.id, label: t.name }))} /></Field>
          {op === 'group' && (
            <>
              <Field group label="Group by">{chips(headers, keys, setKeys)}</Field>
              <Field group label="Aggregations">
                <div className="space-y-1">
                  {aggs.map((a, i) => (
                    <div key={i} className="flex gap-1">
                      <Select value={a.agg} onChange={v => setAggs(x => x.map((y, j) => (j === i ? { ...y, agg: v as Agg } : y)))} options={(['sum', 'avg', 'count', 'countDistinct', 'min', 'max', 'median'] as Agg[]).map(g => ({ value: g, label: AGG_LABEL[g] }))} className="w-32" />
                      <Select value={a.column} onChange={v => setAggs(x => x.map((y, j) => (j === i ? { ...y, column: v } : y)))} options={opt(headers)} />
                      <button type="button" className="text-slate-400 hover:text-red-600" onClick={() => setAggs(x => x.filter((_, j) => j !== i))}><X className="h-4 w-4" /></button>
                    </div>
                  ))}
                  <Btn size="sm" variant="ghost" onClick={() => setAggs(x => [...x, { column: headers.find((_, i) => ds?.types[i] === 'number') ?? headers[0], agg: 'sum' }])}><Plus className="h-3.5 w-3.5" />Add aggregation</Btn>
                </div>
              </Field>
            </>
          )}
          {op === 'unpivot' && <Field group label="Keep these columns (all others become Attribute / Value rows)">{chips(headers, keep, setKeep)}</Field>}
          {op === 'merge' && (
            <>
              <Field label="Match column in source"><Select value={lk} onChange={setLk} placeholder="Column…" options={opt(headers)} /></Field>
              <Field label="Join with table"><Select value={rid} onChange={v => { setRid(v); const d = model.dataset(v); setRk(d?.headers.find(h => h.toLowerCase() === lk.toLowerCase()) ?? ''); setRcols([]); }} placeholder="Table…" options={tables.filter(t => t.id !== tid).map(t => ({ value: t.id, label: t.name }))} /></Field>
              {rds && <Field label="Matching column"><Select value={rk} onChange={setRk} placeholder="Column…" options={opt(rds.headers)} /></Field>}
              <Field label="Join kind"><Select value={kind} onChange={v => setKind(v as JoinKind)} options={[{ value: 'left', label: 'Left outer (all source rows)' }, { value: 'inner', label: 'Inner (matching rows only)' }, { value: 'full', label: 'Full outer (all rows from both)' }, { value: 'anti', label: 'Left anti (source rows with no match)' }]} /></Field>
              {rds && kind !== 'anti' && <Field group label="Columns to bring in">{chips(rds.headers.filter(h => h.toLowerCase() !== rk.toLowerCase()), rcols, setRcols)}</Field>}
            </>
          )}
          {op === 'append' && <Field group label="Append rows from">{chips(tables.filter(t => t.id !== tid).map(t => t.name), others.map(o => tables.find(t => t.id === o)!.name), names => setOthers(names.map(n => tables.find(t => t.name === n)!.id)))}</Field>}
          <Field label="New table name"><TextInput value={name} onChange={e => setName(e.target.value)} placeholder={ds ? `${ds.table.name}_${op}` : ''} /></Field>
        </div>
        <Preview grid={result} />
      </div>
    </Modal>
  );
}

function Preview({ grid }: { grid: Grid | null }) {
  if (!grid) return <div className="flex min-h-[240px] items-center justify-center rounded-lg border border-dashed border-slate-300 text-sm text-slate-400">Preview appears here</div>;
  return (
    <div className="max-h-[420px] overflow-auto rounded-lg border border-slate-200">
      <table className="text-xs">
        <thead className="sticky top-0 bg-slate-50"><tr>{(grid[0] as Raw[]).map((h, i) => <th key={i} className="whitespace-nowrap border-b border-slate-200 px-3 py-1.5 text-left font-semibold text-slate-600">{String(h)}</th>)}</tr></thead>
        <tbody>
          {grid.slice(1, 101).map((row, r) => (
            <tr key={r} className="border-b border-slate-100">{row.map((v, c) => <td key={c} className={cx('whitespace-nowrap px-3 py-1', typeof v === 'number' && 'text-right tabular-nums')}>{typeof v === 'number' ? formatValue(v, '#,##0.##').text : v === null ? '' : String(v)}</td>)}</tr>
          ))}
        </tbody>
      </table>
      {grid.length > 101 && <div className="px-3 py-1.5 text-xs text-slate-500">Showing 100 of {grid.length - 1} rows.</div>}
    </div>
  );
}

export { Checkbox };
