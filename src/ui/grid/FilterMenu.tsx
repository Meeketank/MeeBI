import { useMemo, useState } from 'react';
import { ArrowDownAZ, ArrowDownZA, FilterX } from 'lucide-react';
import { useStore } from '../../store/store';
import { Popover, Btn, TextInput, Select, type AnchorRect } from '../common';
import type { Value, CondOp } from '../../engine/types';
import { displayText, criterionTest } from './geometry';
import { COND_LABEL } from '../../engine/model';

const OPS: CondOp[] = ['eq', 'neq', 'gt', 'gte', 'lt', 'lte', 'between', 'contains', 'notContains', 'begins', 'ends', 'blank', 'notBlank'];

export function FilterMenu({ col, anchor, onClose, getValue }: { col: number; anchor: AnchorRect; onClose: () => void; getValue: (r: number, c: number) => Value }) {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId)!);
  const f = sheet.filter!;
  const current = f.criteria[col];
  const [search, setSearch] = useState('');
  const [mode, setMode] = useState<'values' | 'condition'>(current?.kind === 'condition' ? 'condition' : 'values');
  const [op, setOp] = useState<CondOp>(current?.kind === 'condition' ? current.op : 'contains');
  const [v1, setV1] = useState(current?.kind === 'condition' ? current.value : '');
  const [v2, setV2] = useState(current?.kind === 'condition' ? current.value2 ?? '' : '');

  // distinct values among rows visible under the *other* column filters
  const values = useMemo(() => {
    const others = Object.entries(f.criteria).filter(([c]) => +c !== col).map(([c, cr]) => ({ c: +c, t: criterionTest(cr) }));
    const counts = new Map<string, number>();
    for (let r = f.range.r1 + 1; r <= f.range.r2; r++) {
      if (others.some(o => { const v = getValue(r, o.c); return !o.t(v, displayText(sheet, r, o.c, v)); })) continue;
      const t = displayText(sheet, r, col, getValue(r, col));
      counts.set(t, (counts.get(t) || 0) + 1);
    }
    return [...counts.entries()].sort((a, b) => {
      if (a[0] === '') return 1; if (b[0] === '') return -1;
      const na = Number(a[0].replace(/[,₹$%]/g, '')), nb = Number(b[0].replace(/[,₹$%]/g, ''));
      if (!isNaN(na) && !isNaN(nb)) return na - nb;
      return a[0].localeCompare(b[0]);
    });
  }, [f, col, sheet, getValue]);

  const [checked, setChecked] = useState<Set<string>>(() => new Set(current?.kind === 'values' ? current.values : values.map(v => v[0])));
  const shown = values.filter(([t]) => (t || '(Blanks)').toLowerCase().includes(search.toLowerCase()));
  const allChecked = shown.every(([t]) => checked.has(t));

  const apply = () => {
    const s = useStore.getState();
    if (mode === 'condition') s.setFilterCriterion(col, { kind: 'condition', op, value: v1, value2: v2 });
    else if (checked.size === values.length) s.setFilterCriterion(col, null);
    else s.setFilterCriterion(col, { kind: 'values', values: [...checked] });
    onClose();
  };
  const sort = (asc: boolean) => {
    useStore.getState().sort(f.range, [{ col, asc }], true);
    onClose();
  };

  return (
    <Popover anchor={anchor} onClose={onClose} className="w-72 p-2 text-sm">
      <button type="button" className="flex w-full items-center gap-2 rounded px-2 py-1.5 hover:bg-slate-100" onClick={() => sort(true)}><ArrowDownAZ className="h-4 w-4 text-slate-500" />Sort smallest to largest / A to Z</button>
      <button type="button" className="flex w-full items-center gap-2 rounded px-2 py-1.5 hover:bg-slate-100" onClick={() => sort(false)}><ArrowDownZA className="h-4 w-4 text-slate-500" />Sort largest to smallest / Z to A</button>
      <button type="button" disabled={!current} className="flex w-full items-center gap-2 rounded px-2 py-1.5 hover:bg-slate-100 disabled:opacity-40" onClick={() => { useStore.getState().setFilterCriterion(col, null); onClose(); }}><FilterX className="h-4 w-4 text-slate-500" />Clear filter from this column</button>
      <div className="my-2 flex rounded-md bg-slate-100 p-0.5 text-xs">
        {(['values', 'condition'] as const).map(m => (
          <button type="button" key={m} onClick={() => setMode(m)} className={`flex-1 rounded px-2 py-1 ${mode === m ? 'bg-white font-medium shadow-sm' : 'text-slate-600'}`}>{m === 'values' ? 'By values' : 'By condition'}</button>
        ))}
      </div>
      {mode === 'values' ? (
        <>
          <TextInput placeholder="Search" value={search} onChange={e => setSearch(e.target.value)} autoFocus />
          <div className="mt-2 max-h-56 overflow-auto rounded border border-slate-200 p-1">
            <label className="flex items-center gap-2 px-1 py-0.5 font-medium">
              <input type="checkbox" checked={allChecked} onChange={e => setChecked(prev => { const n = new Set(prev); shown.forEach(([t]) => (e.target.checked ? n.add(t) : n.delete(t))); return n; })} />
              (Select all)
            </label>
            {shown.slice(0, 1000).map(([t, n]) => (
              <label key={t} className="flex items-center gap-2 px-1 py-0.5">
                <input type="checkbox" checked={checked.has(t)} onChange={e => setChecked(prev => { const x = new Set(prev); if (e.target.checked) x.add(t); else x.delete(t); return x; })} />
                <span className="flex-1 truncate">{t || '(Blanks)'}</span>
                <span className="text-xs text-slate-400">{n}</span>
              </label>
            ))}
          </div>
        </>
      ) : (
        <div className="space-y-2">
          <Select value={op} onChange={v => setOp(v as CondOp)} options={OPS.map(o => ({ value: o, label: COND_LABEL[o] }))} />
          {op !== 'blank' && op !== 'notBlank' && <TextInput value={v1} onChange={e => setV1(e.target.value)} placeholder="Value" autoFocus />}
          {op === 'between' && <TextInput value={v2} onChange={e => setV2(e.target.value)} placeholder="and" />}
        </div>
      )}
      <div className="mt-3 flex justify-end gap-2">
        <Btn size="sm" onClick={onClose}>Cancel</Btn>
        <Btn size="sm" variant="primary" onClick={apply} disabled={mode === 'values' && checked.size === 0}>OK</Btn>
      </div>
    </Popover>
  );
}
