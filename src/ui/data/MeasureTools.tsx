// Helpers for the measure editor: write a measure from a sentence, quick
// measures, what-if parameters and DAX suggestions while typing.

import { useMemo, useState } from 'react';
import { Sparkles } from 'lucide-react';
import { useStore } from '../../store/store';
import { isError, type Value } from '../../engine/types';
import { formatValue } from '../../engine/format';
import { QUICK_MEASURES, measureFromEnglish, whatIfParts, colRef, type QuickInputs, type EnglishMeasure } from '../../engine/quickMeasures';
import { DAX_HELP, DAX_KEYWORDS } from '../../engine/formula/help-dax';
import { askAssist } from '../../macros/assist';
import { daxFromEnglish } from '../../engine/daxFromEnglish';
import { useUi } from '../../store/ui';
import { Btn, Field, Modal, Select, TextInput, cx } from '../common';

export const formatFor = (f?: 'percent' | 'whole') => (f === 'percent' ? '0.0%' : f === 'whole' ? '#,##0' : undefined);

/** "Describe it": a sentence becomes a measure. The built-in reader goes first; the helper only sees names. */
export function DescribeMeasure({ onMade }: { onMade: (m: EnglishMeasure) => void }) {
  const model = useStore(s => s.model);
  const [words, setWords] = useState('');
  const [msg, setMsg] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const run = async () => {
    const text = words.trim();
    if (!text) return;
    setMsg(null);
    let m = measureFromEnglish(model, text);
    // the full reader: typos, everyday words, filters like "east or west", "in 2025", "not widget"
    const d = daxFromEnglish(model, text);
    if (d && d.kind === 'measure' && (!m || d.dax.length >= m.formula.length)) m = { name: d.name, formula: d.dax, format: d.format, explain: d.explain };
    if (d && d.kind !== 'measure') { useUi.getState().open('daxEnglish', { text }); return; }
    if (!m) {
      setBusy(true);
      const s = useStore.getState();
      const sheets = [
        ...s.wb.tables.map(t => ({ name: t.name, columns: model.dataset(t.id)?.headers ?? [] })),
        ...(s.wb.measures.length ? [{ name: 'Measures', columns: s.wb.measures.map(x => x.name) }] : []),
      ];
      const reply = await askAssist(`create a measure for ${text}`, sheets);
      setBusy(false);
      for (const line of reply?.split('\n') ?? []) {
        m = measureFromEnglish(model, line.replace(/^.*?\bmeasure\b\s*(?:for|of|showing)?\s*/i, ''));
        if (m) break;
      }
    }
    if (m) { onMade(m); setMsg(`Made: ${m.explain}.`); }
    else setMsg('I could not work that out. Name a column or measure, for example "revenue year to date", "rank customers by sales" or "units for the North region".');
  };
  return (
    <div className="mb-4 max-w-3xl rounded-lg border border-blue-200 bg-blue-50/60 p-3">
      <div className="mb-1.5 flex items-center gap-1.5 text-sm font-medium text-blue-900"><Sparkles className="h-4 w-4" />Describe it in your own words</div>
      <div className="flex gap-2">
        <TextInput value={words} onChange={e => setWords(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') void run(); }}
          placeholder="e.g. sales year to date, profit vs last year, rank customers by revenue" className="flex-1" aria-label="Describe the measure" />
        <Btn variant="primary" onClick={() => void run()} disabled={!words.trim() || busy}>{busy ? 'Thinking' : 'Write it'}</Btn>
      </div>
      {msg && <div className="mt-1.5 text-xs text-slate-600">{msg}</div>}
    </div>
  );
}

/** Columns of every table as Table[Column] choices. */
function useColumns() {
  const tables = useStore(s => s.wb.tables);
  const model = useStore(s => s.model);
  return useMemo(() => tables.flatMap(t => {
    const ds = model.dataset(t.id);
    return (ds?.headers ?? []).map((h, i) => ({ ref: colRef(t.name, h), label: `${t.name} · ${h}`, type: ds!.types[i] }));
  }), [tables, model]);
}

export function QuickMeasureDialog({ onClose, onUse }: { onClose: () => void; onUse: (name: string, formula: string, format?: string) => void }) {
  const measures = useStore(s => s.wb.measures);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const cols = useColumns();
  const bases = useMemo(() => [
    ...measures.map(m => ({ value: `[${m.name}]`, label: m.name })),
    ...cols.filter(c => c.type === 'number').map(c => ({ value: `SUM(${c.ref})`, label: `Sum of ${c.label}` })),
    ...cols.filter(c => c.type === 'number').map(c => ({ value: `AVERAGE(${c.ref})`, label: `Average of ${c.label}` })),
  ], [measures, cols]);
  const [id, setId] = useState(QUICK_MEASURES[0].id);
  const [p, setP] = useState<QuickInputs>(() => ({
    base: bases[0]?.value ?? '',
    base2: bases[1]?.value ?? bases[0]?.value,
    category: cols.find(c => c.type === 'text')?.ref,
    date: cols.find(c => c.type === 'date')?.ref,
    value: '',
    n: 3,
  }));
  const qm = QUICK_MEASURES.find(q => q.id === id)!;
  const formula = qm.make(p);
  const missing = (qm.needs.includes('date') && !p.date) || (qm.needs.includes('category') && !p.category) || !p.base;
  const preview: Value = useMemo(() => (missing ? null : model.evalMeasure(formula, [])), [formula, missing, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const label = (v?: string) => bases.find(b => b.value === v)?.label ?? v ?? '';
  const name = `${qm.label} of ${label(p.base)}`.replace(/^(.+?) of (Sum of )/, '$1 of ');
  const set = (k: keyof QuickInputs) => (v: string) => setP(x => ({ ...x, [k]: k === 'n' ? Number(v) : v }));
  const groups = [...new Set(QUICK_MEASURES.map(q => q.group))];
  return (
    <Modal title="Quick measure" onClose={onClose} width={560}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={missing} onClick={() => onUse(name, formula, qm.format === 'percent' ? '0.0%' : qm.format === 'whole' ? '#,##0' : undefined)}>Use this</Btn></>}>
      <div className="grid gap-3 sm:grid-cols-2">
        <Field label="Calculation">
          <select value={id} onChange={e => setId(e.target.value)} className="h-8 w-full rounded-md border border-slate-300 bg-white px-2 text-sm">
            {groups.map(g => <optgroup key={g} label={g}>{QUICK_MEASURES.filter(q => q.group === g).map(q => <option key={q.id} value={q.id}>{q.label}</option>)}</optgroup>)}
          </select>
        </Field>
        <Field label="Value"><Select value={p.base} onChange={set('base')} options={bases} /></Field>
        {qm.needs.includes('base2') && <Field label={id === 'wavgPer' ? 'Weight' : 'Second value'}><Select value={p.base2 ?? ''} onChange={set('base2')} options={bases} /></Field>}
        {qm.needs.includes('category') && <Field label="Category"><Select value={p.category ?? ''} onChange={set('category')} placeholder="Pick a column" options={cols.filter(c => c.type !== 'number').map(c => ({ value: c.ref, label: c.label }))} /></Field>}
        {qm.needs.includes('date') && <Field label="Dates"><Select value={p.date ?? ''} onChange={set('date')} placeholder="Pick a date column" options={cols.filter(c => c.type === 'date').map(c => ({ value: c.ref, label: c.label }))} /></Field>}
        {qm.needs.includes('value') && <Field label="Filter value"><TextInput value={p.value ?? ''} onChange={e => set('value')(e.target.value)} placeholder="e.g. North" /></Field>}
        {qm.needs.includes('n') && <Field label={id === 'rolling' ? 'Months' : 'How many'}><TextInput type="number" min={1} value={p.n ?? 3} onChange={e => set('n')(e.target.value)} /></Field>}
      </div>
      <pre className="mt-3 max-h-40 overflow-auto whitespace-pre-wrap rounded-md bg-slate-900 p-2.5 font-mono text-xs text-slate-100">{formula}</pre>
      <div className={cx('mt-2 text-sm', isError(preview) ? 'text-red-700' : 'text-slate-700')}>
        {missing ? 'Pick the columns above.' : isError(preview) ? (preview.detail ?? preview.code) : <>Result with no filters: <b className="tabular-nums">{formatValue(preview, qm.format === 'percent' ? '0.0%' : '#,##0.##').text || '(blank)'}</b></>}
      </div>
    </Modal>
  );
}

export function WhatIfDialog({ onClose, onMade }: { onClose: () => void; onMade: (measureId: string) => void }) {
  const [name, setName] = useState('Discount');
  const [min, setMin] = useState('0');
  const [max, setMax] = useState('0.5');
  const [step, setStep] = useState('0.05');
  const [value, setValue] = useState('0.1');
  const s = useStore.getState();
  const parts = whatIfParts({ name: name.trim() || 'Parameter', min: Number(min), max: Number(max), step: Number(step), value: Number(value) });
  const clash = s.wb.tables.some(t => t.name.toLowerCase() === name.trim().toLowerCase()) || s.wb.sheets.some(x => x.name.toLowerCase() === name.trim().toLowerCase());
  const create = () => {
    const st = useStore.getState();
    const t = st.createTableFromGrid(name.trim(), parts.grid);
    if (!t) return;
    const m = st.addMeasure({ name: parts.measureName, tableId: t.id, formula: parts.formula(t.name), format: '#,##0.##' });
    st.toast(`What-if parameter "${name.trim()}" made. Add a slicer on ${t.name}[${name.trim()}] to a report, then use [${parts.measureName}] in your measures.`, 'success');
    onMade(m.id);
  };
  return (
    <Modal title="What-if parameter" onClose={onClose} width={440}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!!parts.error || !name.trim() || clash} onClick={create}>Create</Btn></>}>
      <p className="mb-3 text-sm text-slate-600">A list of values you can pick from a slicer, and a measure that holds the picked value. Use it in other measures to try out changes, like <code>[Revenue] * (1 - [{parts.measureName}])</code>.</p>
      <div className="grid gap-3 sm:grid-cols-2">
        <Field label="Name"><TextInput value={name} onChange={e => setName(e.target.value)} /></Field>
        <Field label="Default"><TextInput type="number" value={value} onChange={e => setValue(e.target.value)} /></Field>
        <Field label="Minimum"><TextInput type="number" value={min} onChange={e => setMin(e.target.value)} /></Field>
        <Field label="Maximum"><TextInput type="number" value={max} onChange={e => setMax(e.target.value)} /></Field>
        <Field label="Increment"><TextInput type="number" value={step} onChange={e => setStep(e.target.value)} /></Field>
      </div>
      <div className="mt-2 text-xs text-slate-500">
        {parts.error ?? (clash ? 'A table or sheet with this name already exists.' : `${parts.grid.length - 1} values from ${min} to ${max}. A new sheet "${name.trim()}" holds them; your other sheets stay as they are.`)}
      </div>
    </Modal>
  );
}

/** Suggestions for the word being typed in a measure formula, and the help for the function around the cursor. */
export function DaxSuggest({ text, caret, onPick }: { text: string; caret: number; onPick: (from: number, insert: string) => void }) {
  const tables = useStore(s => s.wb.tables);
  const measures = useStore(s => s.wb.measures);
  const model = useStore(s => s.model);
  const before = text.slice(0, caret);
  const word = /([A-Za-z_][A-Za-z0-9_.]*|\[[^\]]*|[A-Za-z_][A-Za-z0-9_]*\[[^\]]*)$/.exec(before)?.[1] ?? '';
  const items = useMemo(() => {
    if (word.length < 1) return [];
    const w = word.toLowerCase();
    const out: { label: string; insert: string; hint?: string }[] = [];
    const tableCol = /^([A-Za-z_][A-Za-z0-9_]*)\[(.*)$/.exec(word);
    if (tableCol) {
      const t = tables.find(x => x.name.toLowerCase() === tableCol[1].toLowerCase());
      for (const h of (t && model.dataset(t.id)?.headers) ?? []) if (h.toLowerCase().includes(tableCol[2].toLowerCase())) out.push({ label: `${t!.name}[${h}]`, insert: `${t!.name}[${h}]` });
      return out.slice(0, 10);
    }
    if (word.startsWith('[')) {
      const q = word.slice(1).toLowerCase();
      for (const m of measures) if (m.name.toLowerCase().includes(q)) out.push({ label: `[${m.name}]`, insert: `[${m.name}]`, hint: 'measure' });
      return out.slice(0, 10);
    }
    for (const [n, sig] of DAX_HELP) if (n.toLowerCase().startsWith(w) && n !== 'VAR') out.push({ label: n, insert: n + '(', hint: sig });
    for (const k of DAX_KEYWORDS) if (k.toLowerCase().startsWith(w)) out.push({ label: k, insert: k + ' ' });
    for (const t of tables) {
      if (t.name.toLowerCase().startsWith(w)) out.push({ label: t.name, insert: t.name, hint: 'table' });
      for (const h of model.dataset(t.id)?.headers ?? []) if (h.toLowerCase().startsWith(w)) out.push({ label: `${t.name}[${h}]`, insert: `${t.name}[${h}]`, hint: 'column' });
    }
    for (const m of measures) if (m.name.toLowerCase().startsWith(w)) out.push({ label: `[${m.name}]`, insert: `[${m.name}]`, hint: 'measure' });
    return out.filter(x => x.label.toLowerCase() !== w).slice(0, 10);
  }, [word, tables, measures, model]);
  // the function whose brackets the cursor is in
  let depth = 0, fn = '';
  for (let i = before.length - 1; i >= 0; i--) {
    const ch = before[i];
    if (ch === ')') depth++;
    else if (ch === '(') { if (depth === 0) { fn = /([A-Za-z_][A-Za-z0-9_.]*)$/.exec(before.slice(0, i))?.[1]?.toUpperCase() ?? ''; break; } depth--; }
  }
  const help = DAX_HELP.find(([n]) => n === fn);
  if (!items.length && !help) return null;
  return (
    <div className="mt-1 rounded-md border border-slate-200 bg-white p-1.5 text-xs">
      {help && <div className="mb-1 px-1 text-slate-600"><span className="font-mono text-slate-900">{help[1]}</span> {help[2]}</div>}
      {items.length > 0 && (
        <div className="flex flex-wrap gap-1">
          {items.map(x => (
            <button type="button" key={x.label + x.insert} title={x.hint} onMouseDown={e => { e.preventDefault(); onPick(caret - word.length, x.insert); }}
              className="rounded bg-slate-100 px-1.5 py-0.5 font-mono text-slate-800 hover:bg-blue-100">{x.label}</button>
          ))}
        </div>
      )}
    </div>
  );
}
