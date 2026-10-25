// "Write DAX from English": type what you want, the way you would say it (spelling mistakes and all),
// and get the DAX for a measure, a calculated column or a pivot (a DAX query), with its result shown
// straight away. The DAX can be changed before it is added.

import { useEffect, useMemo, useState } from 'react';
import { Sparkles, Copy, Play, Plus, Table2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { isError, type Raw, type Value } from '../../engine/types';
import { formatValue } from '../../engine/format';
import { daxFromEnglish, type DaxDraft } from '../../engine/daxFromEnglish';
import { runDaxQuery } from '../../engine/daxQuery';
import { addSheet } from '../../engine/workbook';
import { Modal, Btn, TextInput, cx } from '../common';
import { formatFor } from './MeasureTools';
import { openDaxQuery } from './DaxQueryView';
import { useDataNav } from './ModelTools';

const show = (v: Value, fmt?: string) => (v === null || v === undefined ? '(blank)' : isError(v) ? `${v.code}${v.detail ? ` (${v.detail})` : ''}` : typeof v === 'number' ? formatValue(v, fmt ?? (Math.abs(v) < 1 && v !== 0 ? '0.00%' : '#,##0.##')).text : String(v));

/** Examples made from the open data, so they work when clicked. */
function useExamples(): string[] {
  const wb = useStore(s => s.wb), model = useStore(s => s.model);
  return useMemo(() => {
    const t = wb.tables[0];
    const ds = t ? model.dataset(t.id) : undefined;
    if (!t || !ds) return ['total sales', 'sales by region', 'profit margin'];
    const nums = ds.headers.filter((_, i) => ds.types[i] === 'number');
    const texts = ds.headers.filter((_, i) => ds.types[i] === 'text');
    const n = (nums.find(h => /revenue|sales|amount|profit|value/i.test(h)) ?? nums[0] ?? 'rows').toLowerCase();
    const c = (texts[0] ?? '').toLowerCase();
    const v = texts[0] ? String(ds.cols[ds.headers.indexOf(texts[0])].find(x => typeof x === 'string' && x) ?? '') : '';
    const out = [`totl ${n}`, c && `${n} by ${c}`, v && `${n} for ${v.toLowerCase()} only`, `${n} year to date`, c && `top 5 ${c} by ${n}`, nums[1] && `${n} divided by ${nums[1].toLowerCase()}`, c && `pivot of ${n} by ${c} and month`, nums[1] && `new column ${n} times ${nums[1].toLowerCase()}`];
    return out.filter((x): x is string => !!x);
  }, [wb, model]);
}

export function DaxEnglishDialog({ onClose, initial }: { onClose: () => void; initial?: string }) {
  const model = useStore(s => s.model);
  const examples = useExamples();
  const [words, setWords] = useState(initial ?? '');
  const [draft, setDraft] = useState<DaxDraft | null>(null);
  const [dax, setDax] = useState('');
  const [name, setName] = useState('');
  const [tried, setTried] = useState(false);
  // read as the person types (after a short pause)
  useEffect(() => {
    const t = setTimeout(() => {
      if (!words.trim()) { setDraft(null); setTried(false); return; }
      let d: DaxDraft | null = null;
      try { d = daxFromEnglish(model, words); } catch { d = null; }
      setDraft(d); setTried(true);
      if (d) { setDax(d.dax); setName(d.name); }
    }, 250);
    return () => clearTimeout(t);
  }, [words, model]);

  // the result of the DAX as written now
  const result = useMemo(() => {
    if (!draft || !dax.trim()) return null;
    try {
      if (draft.kind === 'query') { const r = runDaxQuery(model.wb, model.engine, dax)[0]; return r ? { table: r } : null; }
      if (draft.kind === 'measure') return { value: model.evalMeasure(dax, []) };
    } catch (e) { return { error: e instanceof Error ? e.message : String(e) }; }
    return null;
  }, [draft, dax, model]);

  const s = useStore.getState;
  const addMeasure = () => {
    if (!draft) return;
    const tableId = draft.tableId ?? s().wb.tables[0]?.id;
    if (!tableId) return;
    s().addMeasure({ name: name.trim() || draft.name, tableId, formula: dax, format: formatFor(draft.format) });
    s().toast(`Measure "${name.trim() || draft.name}" added. Use it in pivots, charts and reports.`, 'success');
    onClose();
  };
  const addColumn = () => {
    if (!draft?.tableId || !draft.formula) return;
    const err = s().addCalculatedColumn(draft.tableId, name.trim() || draft.name, draft.formula);
    if (err) s().toast(err, 'error'); else { s().toast(`Column "${name.trim() || draft.name}" added to every row.`, 'success'); onClose(); }
  };
  const toSheet = () => {
    if (!result || !('table' in result) || !result.table) return;
    const r = result.table;
    const grid: Raw[][] = [r.headers.map(h => h.replace(/^\[|\]$/g, '').replace(/^.*\[(.*)\]$/, '$1')), ...r.rows.map(row => row.map(v => (isError(v) ? v.code : v) as Raw))];
    let id = '';
    s().commit('DAX query results to a sheet', w => { const made = addSheet(w, (name.trim() || 'DAX result').slice(0, 28), grid); id = made.sheet.id; return made.wb; });
    s().setActiveSheet(id); s().setView('sheet');
    onClose();
  };
  const copy = () => { void navigator.clipboard?.writeText(dax).then(() => s().toast('DAX copied.', 'success'), () => {}); };

  return (
    <Modal title={<span className="flex items-center gap-2"><Sparkles className="h-4 w-4 text-violet-600" />Write DAX from English</span>} onClose={onClose} width={760}
      footer={<>
        <Btn variant="ghost" className="mr-auto" disabled={!dax} onClick={copy}><Copy className="h-3.5 w-3.5" />Copy DAX</Btn>
        <Btn onClick={onClose}>Close</Btn>
        {draft?.kind === 'measure' && <Btn variant="primary" onClick={addMeasure}><Plus className="h-3.5 w-3.5" />Add measure</Btn>}
        {draft?.kind === 'column' && <Btn variant="primary" onClick={addColumn}><Plus className="h-3.5 w-3.5" />Add column</Btn>}
        {draft?.kind === 'query' && <Btn onClick={() => { useUi.getState().close(); openDaxQuery(dax); useDataNav.getState().set({ tab: 'query' }); s().setView('data'); }}><Play className="h-3.5 w-3.5" />Open in DAX query</Btn>}
        {draft?.kind === 'query' && <Btn variant="primary" onClick={toSheet}><Table2 className="h-3.5 w-3.5" />Put on a new sheet</Btn>}
      </>}>
      <p className="mb-2 text-sm text-slate-600">Say what you want in your own words. Spelling mistakes are fine. It writes a measure, a new column, or a pivot as a DAX query, and shows the answer.</p>
      <TextInput value={words} onChange={e => setWords(e.target.value)} autoFocus aria-label="What do you want to work out"
        placeholder="e.g. totl sales for east and west in 2025, profit by product, new column price times units" className="w-full" />
      <div className="mt-2 flex flex-wrap gap-1.5">
        {examples.map(x => <button key={x} type="button" onClick={() => setWords(x)} className="rounded-full bg-slate-100 px-2.5 py-0.5 text-[11px] text-slate-700 hover:bg-violet-50 hover:text-violet-700">{x}</button>)}
      </div>
      {tried && !draft && <p className="mt-3 rounded-md bg-amber-50 px-3 py-2 text-sm text-amber-800">I could not work that out yet. Name a column or a value from your data, for example "{examples[1] ?? examples[0]}".</p>}
      {draft && (
        <div className="mt-3 flex flex-col gap-2">
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <span className={cx('rounded-full px-2 py-0.5 font-medium', draft.kind === 'measure' ? 'bg-blue-100 text-blue-800' : draft.kind === 'column' ? 'bg-emerald-100 text-emerald-800' : 'bg-violet-100 text-violet-800')}>
              {draft.kind === 'measure' ? 'Measure' : draft.kind === 'column' ? 'Calculated column' : 'Pivot (DAX query)'}
            </span>
            <span className="text-slate-600">{draft.explain}</span>
            {draft.fixes.length > 0 && <span className="text-slate-400">Read {draft.fixes.map(([a, b]) => `"${a}" as "${b}"`).join(', ')}.</span>}
          </div>
          {draft.kind !== 'query' && (
            <label className="flex items-center gap-2 text-sm"><span className="w-12 text-slate-500">Name</span><TextInput value={name} onChange={e => setName(e.target.value)} className="flex-1" /></label>
          )}
          <textarea value={dax} onChange={e => setDax(e.target.value)} spellCheck={false} aria-label="DAX" rows={Math.min(14, dax.split('\n').length + 1)}
            onKeyDown={e => e.stopPropagation()}
            className="w-full resize-y rounded-lg border border-slate-300 bg-slate-50 p-2.5 font-mono text-[12.5px] text-slate-800 focus:border-blue-500 focus:outline-none" />
          {draft.kind === 'column' && draft.formula && <div className="text-xs text-slate-500">On the sheet this is <code className="rounded bg-slate-100 px-1">{draft.formula}</code></div>}
          {result && 'value' in result && <div className="rounded-md bg-blue-50 px-3 py-2 text-sm"><span className="text-slate-500">Answer now: </span><b className="text-blue-900">{show(result.value as Value, formatFor(draft.format))}</b></div>}
          {result && 'error' in result && <div className="rounded-md bg-red-50 px-3 py-2 text-sm text-red-700">{String(result.error)}</div>}
          {result && 'table' in result && result.table && (
            result.table.error ? <div className="rounded-md bg-red-50 px-3 py-2 text-sm text-red-700">{result.table.error}</div> : (
              <div className="max-h-64 overflow-auto rounded-md border border-slate-200">
                <table className="w-full text-xs">
                  <thead className="sticky top-0 bg-slate-50"><tr>{result.table.headers.map(h => <th key={h} className="px-2 py-1 text-left font-semibold text-slate-600">{h.replace(/^\[|\]$/g, '').replace(/^.*\[(.*)\]$/, '$1')}</th>)}</tr></thead>
                  <tbody>{result.table.rows.slice(0, 100).map((r, i) => <tr key={i} className="border-t border-slate-100">{r.map((v, j) => <td key={j} className={cx('px-2 py-1', typeof v === 'number' && 'text-right tabular-nums')}>{show(v)}</td>)}</tr>)}</tbody>
                </table>
                {result.table.rows.length > 100 && <div className="px-2 py-1 text-[11px] text-slate-400">First 100 of {result.table.rows.length.toLocaleString()} rows.</div>}
              </div>
            )
          )}
        </div>
      )}
    </Modal>
  );
}
