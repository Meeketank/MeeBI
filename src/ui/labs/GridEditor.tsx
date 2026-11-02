// The table an add-in asks for: type or paste numbers, add and name rows and columns, or fill it
// from the selected cells of the sheet.

import { useState } from 'react';
import { ClipboardPaste, Plus, Table2, X } from 'lucide-react';
import { Btn, TextArea, cx } from '../common';
import { useStore } from '../../store/store';
import { gridFromText } from '../../engine/labs/grid';
import type { GridSpec, GridValue } from '../../engine/labs/types';
import { isError } from '../../engine/types';
import { formatValue } from '../../engine/format';
import { usedExtent } from '../../engine/workbook';

const MAX_SHOWN = 300;
const cellCls = 'h-7 w-full min-w-[4.5rem] rounded border border-transparent bg-transparent px-1.5 text-xs tabular-nums text-slate-800 hover:border-slate-200 focus:border-blue-500 focus:bg-white focus:outline-none';

/** The selected cells (or, for a single cell, the used part of the sheet) as a table, first row as names. */
export function selectionAsGrid(labels: boolean): GridValue | null {
  const s = useStore.getState();
  if (!s.started) return null;
  const sid = s.activeSheetId;
  const sh = s.wb.sheets.find(x => x.id === sid);
  if (!sh) return null;
  let r = s.selectedRange(sid);
  if (r.r1 === r.r2 && r.c1 === r.c2) {
    const { rows, cols } = usedExtent(sh);
    if (!rows || !cols) return null;
    r = { r1: 0, c1: 0, r2: Math.min(rows, 20001) - 1, c2: Math.min(cols, 60) - 1 };
  }
  const text = (rr: number, cc: number) => {
    const v = s.engine.getValue(sid, rr, cc);
    if (v === null || v === undefined) return '';
    if (isError(v)) return '';
    if (typeof v === 'number') return String(v);
    if (typeof v === 'boolean') return v ? '1' : '0';
    return formatValue(v, undefined).text;
  };
  const head = Array.from({ length: r.c2 - r.c1 + 1 }, (_, j) => text(r.r1, r.c1 + j) || `Column ${j + 1}`);
  const body = Array.from({ length: Math.min(r.r2 - r.r1, 20000) }, (_, i) => Array.from({ length: r.c2 - r.c1 + 1 }, (_, j) => text(r.r1 + 1 + i, r.c1 + j)));
  const cols = labels ? head.slice(1) : head;
  return { cols, rows: body.map(row => (labels ? { label: row[0], cells: row.slice(1) } : { label: '', cells: row })) };
}

/** Fit a pasted or selected table to the spec: fixed columns, extra columns at the end, square tables. */
export function fitGrid(spec: GridSpec, raw: GridValue, prev: GridValue): GridValue {
  const extras = spec.extraCols?.length ?? 0;
  const fixed = spec.fixedCols;
  let cols = fixed ? fixed.slice() : raw.cols.slice(0, Math.max(1, raw.cols.length - extras));
  if (spec.square) cols = raw.rows.map((r, i) => r.label || `State ${i + 1}`);
  const width = cols.length + extras;
  const rows = raw.rows.map(r => ({ label: r.label, cells: Array.from({ length: width }, (_, j) => r.cells[j] ?? '') }));
  return { cols, rows, ...(spec.top ? { top: cols.map((_, j) => prev.top?.[j] ?? '') } : {}), ...(spec.bottom ? { bottom: cols.map((_, j) => prev.bottom?.[j] ?? '') } : {}) };
}

export function GridEditor({ spec, value, onChange }: { spec: GridSpec; value: GridValue; onChange: (g: GridValue) => void }) {
  const [paste, setPaste] = useState<string | null>(null);
  const [note, setNote] = useState('');
  const g = value;
  const extras = spec.extraCols ?? [];
  const editableCols = !spec.fixedCols && !spec.square;
  const width = g.cols.length + extras.length;
  const set = (patch: Partial<GridValue>) => onChange({ ...g, ...patch });
  const setCell = (i: number, j: number, text: string) => set({ rows: g.rows.map((r, k) => (k === i ? { ...r, cells: Array.from({ length: width }, (_, c) => (c === j ? text : r.cells[c] ?? '')) } : r)) });
  const setLabel = (i: number, text: string) => {
    const rows = g.rows.map((r, k) => (k === i ? { ...r, label: text } : r));
    set(spec.square ? { rows, cols: g.cols.map((c, k) => (k === i ? text : c)) } : { rows });
  };
  const addRow = () => {
    const n = g.rows.length + 1;
    const label = spec.rowLabel ? `${spec.rowNoun[0].toUpperCase()}${spec.rowNoun.slice(1)} ${n}` : '';
    if (spec.square) {
      onChange({ ...g, cols: [...g.cols, label], rows: [...g.rows.map(r => ({ ...r, cells: [...r.cells.slice(0, g.cols.length), '0', ...r.cells.slice(g.cols.length)] })), { label, cells: [...g.cols.map(() => '0'), '1'] }], ...(g.bottom ? { bottom: [...g.bottom, '0'] } : {}) });
      return;
    }
    set({ rows: [...g.rows, { label, cells: Array.from({ length: width }, () => '') }] });
  };
  const removeRow = (i: number) => {
    if (spec.square) { onChange({ ...g, cols: g.cols.filter((_, k) => k !== i), rows: g.rows.filter((_, k) => k !== i).map(r => ({ ...r, cells: r.cells.filter((_, k) => k !== i) })), ...(g.bottom ? { bottom: g.bottom.filter((_, k) => k !== i) } : {}) }); return; }
    set({ rows: g.rows.filter((_, k) => k !== i) });
  };
  const addCol = () => {
    const at = g.cols.length;
    const name = `${(spec.colNoun ?? 'column')[0].toUpperCase()}${(spec.colNoun ?? 'column').slice(1)} ${at + 1}`;
    onChange({ ...g, cols: [...g.cols, name], rows: g.rows.map(r => ({ ...r, cells: [...r.cells.slice(0, at), '', ...r.cells.slice(at)] })), ...(g.top ? { top: [...g.top, ''] } : {}), ...(g.bottom ? { bottom: [...g.bottom, ''] } : {}) });
  };
  const removeCol = (j: number) => onChange({ ...g, cols: g.cols.filter((_, k) => k !== j), rows: g.rows.map(r => ({ ...r, cells: r.cells.filter((_, k) => k !== j) })), ...(g.top ? { top: g.top.filter((_, k) => k !== j) } : {}), ...(g.bottom ? { bottom: g.bottom.filter((_, k) => k !== j) } : {}) });
  const setCol = (j: number, name: string) => set({ cols: g.cols.map((c, k) => (k === j ? name : c)) });
  const applyPaste = () => {
    const parsed = gridFromText(paste ?? '', !!spec.rowLabel);
    if (!parsed || !parsed.rows.length) { setNote('Nothing to read. Paste a table with a heading row.'); return; }
    onChange(fitGrid(spec, parsed, g));
    setPaste(null); setNote(`Read ${parsed.rows.length} rows.`);
  };
  const fromSheet = () => {
    const sel = selectionAsGrid(!!spec.rowLabel);
    if (!sel) { setNote('Select the cells on a sheet first (the first row holds the names).'); return; }
    onChange(fitGrid(spec, sel, g));
    setNote(`Took ${sel.rows.length} rows from the sheet.`);
  };
  const shown = g.rows.slice(0, MAX_SHOWN);
  const head = (text: string, j?: number) => (
    <th key={`h${j ?? text}`} className="whitespace-nowrap border-b border-slate-200 bg-slate-50 px-1 py-1 text-left text-[11px] font-semibold text-slate-600">
      {j !== undefined && editableCols ? (
        <span className="flex items-center gap-0.5">
          <input aria-label={`Name of column ${j + 1}`} className={cx(cellCls, 'font-semibold')} value={text} onChange={e => setCol(j, e.target.value)} />
          {g.cols.length > 1 && <button type="button" title="Remove this column" aria-label={`Remove column ${text}`} onClick={() => removeCol(j)} className="rounded p-0.5 text-slate-400 hover:bg-slate-200 hover:text-red-600"><X className="h-3 w-3" /></button>}
        </span>
      ) : <span className="px-1.5">{text}</span>}
    </th>
  );
  const strip = (cells: string[] | undefined, label: string, key: 'top' | 'bottom') => cells && (
    <tr className="bg-blue-50/50">
      {spec.rowLabel && <td className="px-1.5 text-[11px] font-semibold text-blue-800">{label}</td>}
      {g.cols.map((_, j) => <td key={j} className="px-0.5"><input aria-label={`${label}, ${g.cols[j]}`} className={cellCls} value={cells[j] ?? ''} onChange={e => set({ [key]: g.cols.map((__, k) => (k === j ? e.target.value : cells[k] ?? '')) } as Partial<GridValue>)} /></td>)}
      {extras.map(x => <td key={x} />)}
      <td />
    </tr>
  );
  return (
    <div className="space-y-1.5">
      <div className="max-h-[22rem] overflow-auto rounded-lg border border-slate-200 bg-white">
        <table className="w-full border-collapse">
          <thead className="sticky top-0 z-10">
            <tr>
              {spec.rowLabel && head(spec.square ? `${spec.rowLabel} \\ To` : spec.rowLabel)}
              {g.cols.map((c, j) => head(c, j))}
              {extras.map(x => head(x))}
              <th className="w-6 border-b border-slate-200 bg-slate-50" />
            </tr>
          </thead>
          <tbody>
            {strip(g.top, spec.top ?? '', 'top')}
            {shown.map((r, i) => (
              <tr key={i} className="border-b border-slate-100 last:border-0">
                {spec.rowLabel && <td className="px-0.5"><input aria-label={`${spec.rowLabel} ${i + 1}`} className={cx(cellCls, 'font-medium')} value={r.label} onChange={e => setLabel(i, e.target.value)} /></td>}
                {Array.from({ length: width }, (_, j) => (
                  <td key={j} className={cx('px-0.5', j >= g.cols.length && 'bg-amber-50/50')}>
                    <input aria-label={`${r.label || `Row ${i + 1}`}, ${j < g.cols.length ? g.cols[j] : extras[j - g.cols.length]}`} className={cellCls} value={r.cells[j] ?? ''} onChange={e => setCell(i, j, e.target.value)}
                      onPaste={e => {
                        const t = e.clipboardData.getData('text');
                        if (!t.includes('\t') && !t.includes('\n')) return;
                        e.preventDefault();
                        // a block pasted into a cell fills down and across from there
                        const lines = t.replace(/\r/g, '').split('\n').filter((l, k, a) => l || k < a.length - 1).map(l => l.split('\t'));
                        const rows = g.rows.slice();
                        while (rows.length < i + lines.length) rows.push({ label: '', cells: Array.from({ length: width }, () => '') });
                        lines.forEach((ln, a) => { const row = rows[i + a]; const cells = Array.from({ length: width }, (_, c) => row.cells[c] ?? ''); ln.forEach((x, b) => { if (j + b < width) cells[j + b] = x.trim(); }); rows[i + a] = { ...row, cells }; });
                        set({ rows });
                      }} />
                  </td>
                ))}
                <td className="px-0.5"><button type="button" title={`Remove this ${spec.rowNoun}`} aria-label={`Remove ${spec.rowNoun} ${i + 1}`} onClick={() => removeRow(i)} className="rounded p-0.5 text-slate-300 hover:bg-slate-100 hover:text-red-600"><X className="h-3 w-3" /></button></td>
              </tr>
            ))}
            {strip(g.bottom, spec.bottom ?? '', 'bottom')}
          </tbody>
        </table>
        {g.rows.length > MAX_SHOWN && <div className="border-t border-slate-100 px-2 py-1 text-[11px] text-slate-500">Showing {MAX_SHOWN} of {g.rows.length.toLocaleString('en-US')} rows. All of them are used.</div>}
      </div>
      <div className="flex flex-wrap items-center gap-1.5">
        <Btn size="sm" onClick={addRow}><Plus className="h-3.5 w-3.5" />Add {spec.rowNoun}</Btn>
        {editableCols && <Btn size="sm" onClick={addCol}><Plus className="h-3.5 w-3.5" />Add {spec.colNoun ?? 'column'}</Btn>}
        <Btn size="sm" onClick={() => setPaste(paste === null ? '' : null)} aria-expanded={paste !== null}><ClipboardPaste className="h-3.5 w-3.5" />Paste a table</Btn>
        {spec.fromSheet && useStore.getState().started && <Btn size="sm" onClick={fromSheet} title="Select the cells first; the first row holds the names"><Table2 className="h-3.5 w-3.5" />Use selected cells</Btn>}
        {note && <span role="status" className="text-[11px] text-slate-500">{note}</span>}
      </div>
      {paste !== null && (
        <div className="space-y-1.5 rounded-lg border border-slate-200 bg-slate-50 p-2">
          <TextArea rows={4} value={paste} onChange={e => setPaste(e.target.value)} placeholder={`Paste from a spreadsheet or CSV. First row: ${[spec.rowLabel, ...(spec.fixedCols ?? ['names']), ...extras].filter(Boolean).join(', ')}`} aria-label="Pasted table" />
          <div className="flex gap-1.5"><Btn size="sm" variant="primary" onClick={applyPaste}>Use this table</Btn><Btn size="sm" onClick={() => setPaste(null)}>Cancel</Btn></div>
        </div>
      )}
    </div>
  );
}
