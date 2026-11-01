// Ask > Add a table: pick what the question is about straight from the workbook. Existing tables,
// a whole sheet, the cells currently selected, or any range typed in. A range that is not a table yet
// is made into one (so Ask can read it) and its name goes into the question.

import { useMemo, useState } from 'react';
import { Table2, X } from 'lucide-react';
import { Btn, Select, TextInput, cx } from '../common';
import { useStore } from '../../store/store';
import { createTable, currentRegion, usedExtent } from '../../engine/workbook';
import { parseRange, rangeToA1 } from '../../engine/address';
import type { Range, Sheet } from '../../engine/types';
import { isError } from '../../engine/types';

interface Option { key: string; label: string; detail: string; sheetId: string; range: Range; table?: string }

const preview = (sheet: Sheet, rg: Range, get: (sid: string, r: number, c: number) => unknown) =>
  Array.from({ length: Math.min(4, rg.r2 - rg.r1 + 1) }, (_, i) => Array.from({ length: Math.min(5, rg.c2 - rg.c1 + 1) }, (_, j) => { const v = get(sheet.id, rg.r1 + i, rg.c1 + j); return v === null || v === undefined ? '' : isError(v as never) ? (v as { code: string }).code : String(v); }));

export function AskTablePicker({ onPick, onClose }: { onPick: (tableName: string) => void; onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  const sel = useStore.getState().selectedRange();
  const activeId = useStore.getState().activeSheetId;
  const [typedSheet, setTypedSheet] = useState(activeId);
  const [typed, setTyped] = useState('');
  const [chosen, setChosen] = useState<string>('');
  const [error, setError] = useState('');

  const options = useMemo<Option[]>(() => {
    const out: Option[] = [];
    for (const t of wb.tables) {
      const sh = wb.sheets.find(s => s.id === t.sheetId);
      if (!sh || t.big) continue;
      out.push({ key: `t:${t.id}`, label: t.name, detail: `Table on ${sh.name}, ${rangeToA1({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 })}`, sheetId: sh.id, range: { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, table: t.name });
    }
    const active = wb.sheets.find(s => s.id === activeId);
    if (active && (sel.r2 > sel.r1 || sel.c2 > sel.c1)) out.push({ key: 'sel', label: 'The cells I selected', detail: `${active.name}, ${rangeToA1(sel)}`, sheetId: active.id, range: sel });
    for (const sh of wb.sheets) {
      const ext = usedExtent(sh);
      if (!ext.rows) continue;
      const covered = wb.tables.some(t => t.sheetId === sh.id && t.headerRow === 0 && t.endRow >= ext.rows - 1);
      if (covered) continue;
      const rg = sh.id === activeId ? currentRegion(sh, sel.r1, sel.c1) : currentRegion(sh, 0, 0);
      if (rg.r2 > rg.r1) out.push({ key: `s:${sh.id}`, label: `The data on ${sh.name}`, detail: `${rangeToA1(rg)} (${rg.r2 - rg.r1} rows, ${rg.c2 - rg.c1 + 1} columns)`, sheetId: sh.id, range: rg });
    }
    return out;
  }, [wb, activeId, sel]);

  const typedRange = typed.trim() ? parseRange(typed.trim().replace(/^.*!/, '')) : null;
  const all: Option[] = typedRange ? [...options, { key: 'typed', label: `Range ${typed.trim()}`, detail: wb.sheets.find(s => s.id === typedSheet)?.name ?? '', sheetId: typedSheet, range: typedRange }] : options;
  const cur = all.find(o => o.key === chosen);
  const sheetOf = (o: Option) => wb.sheets.find(s => s.id === o.sheetId)!;

  const use = () => {
    if (!cur) return;
    if (cur.table) { onPick(cur.table); return; }
    if (cur.range.r2 <= cur.range.r1) { setError('Pick at least two rows: a heading row and some data.'); return; }
    const sh = sheetOf(cur);
    const base = sh.name.replace(/[^A-Za-z0-9_]/g, '') || 'Data';
    let made = '';
    useStore.getState().commit(`Make a table for Ask (${rangeToA1(cur.range)})`, w => { const r = createTable(w, cur.sheetId, cur.range, base); made = r.table.name; return r.wb; });
    useStore.getState().toast(`Made the table ${made} from ${sh.name}!${rangeToA1(cur.range)} so Ask can read it.`, 'success');
    onPick(made);
  };
  const rows = cur ? preview(sheetOf(cur), cur.range, (sid, r, c) => engine.getValue(sid, r, c)) : [];

  return (
    <div className="mb-3 rounded-xl border border-blue-200 bg-blue-50/40 p-3" role="group" aria-label="Add a table to the question">
      <div className="mb-2 flex items-center justify-between"><div className="flex items-center gap-2 text-sm font-semibold text-slate-800"><Table2 className="h-4 w-4 text-blue-600" />What is your question about?</div><button type="button" onClick={onClose} aria-label="Close table picker" className="rounded p-1 text-slate-500 hover:bg-white"><X className="h-4 w-4" /></button></div>
      <div className="grid gap-1.5 sm:grid-cols-2">
        {all.length === 0 && <div className="text-xs text-slate-500">No data found yet. Type a range below, or add data to a sheet first.</div>}
        {all.map(o => (
          <button key={o.key} type="button" aria-pressed={chosen === o.key} onClick={() => { setChosen(o.key); setError(''); }}
            className={cx('rounded-lg border bg-white px-3 py-2 text-left text-xs', chosen === o.key ? 'border-blue-600 ring-2 ring-blue-500/30' : 'border-slate-200 hover:border-blue-300')}>
            <div className="font-semibold text-slate-800">{o.label}</div><div className="truncate text-slate-500">{o.detail}</div>
          </button>
        ))}
      </div>
      <div className="mt-2 flex flex-wrap items-center gap-2 text-xs">
        <span className="font-medium text-slate-600">Or type a range</span>
        <Select value={typedSheet} onChange={setTypedSheet} options={wb.sheets.map(s => ({ value: s.id, label: s.name }))} aria-label="Sheet" />
        <TextInput className="w-36" value={typed} onChange={e => { setTyped(e.target.value); setChosen('typed'); }} placeholder="A1:F200" aria-label="Range" />
        {typed.trim() && !typedRange && <span className="text-red-600">Not a range such as A1:F200</span>}
      </div>
      {cur && rows.length > 0 && (
        <div className="mt-2 overflow-auto rounded-md border border-slate-200 bg-white"><table className="w-full text-[11px]"><tbody>{rows.map((r, i) => <tr key={i} className={i === 0 ? 'bg-slate-100 font-semibold' : ''}>{r.map((c, j) => <td key={j} className="max-w-[10rem] truncate border-l border-slate-100 px-2 py-0.5 first:border-l-0">{c}</td>)}</tr>)}</tbody></table></div>
      )}
      {error && <div className="mt-1 text-xs text-red-600">{error}</div>}
      <div className="mt-2 flex justify-end gap-2"><Btn size="sm" onClick={onClose}>Cancel</Btn><Btn size="sm" variant="primary" disabled={!cur} onClick={use}>{cur?.table ? 'Ask about this table' : 'Use this range'}</Btn></div>
    </div>
  );
}
