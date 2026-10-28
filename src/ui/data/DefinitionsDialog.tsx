// Data model > Definitions: what the data means, said once and used by Ask, the task tab, briefs and
// English macros. Suggestions from the data are shown apart and only used once accepted.

import { useMemo, useState } from 'react';
import { Trash2, Check } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, cx } from '../common';
import {
  definitionsOf, setTableDefinition, setColumnDefinition, setTerm, removeTerm, saveMetric, removeMetric, describeMetric,
  type AggregationRule, type BlankMeaning, type DateRole, type Direction, type MetricPart, type Unit, type TableDefinition,
} from '../../engine/definitions';
import { suggestTable, checkKey, checkRelationships } from '../../engine/definitions/infer';
import type { Workbook } from '../../engine/types';

type Tab = 'tables' | 'columns' | 'metrics' | 'words' | 'checks';
const TABS: [Tab, string][] = [['tables', 'Tables'], ['columns', 'Columns'], ['metrics', 'Metrics'], ['words', 'Words'], ['checks', 'Keys and relationships']];

const UNITS: Unit[] = ['money', 'percent', 'ratio', 'hours', 'minutes', 'days', 'count', 'quantity', 'score', 'other'];
const ROLES: DateRole[] = ['event', 'reporting', 'signup', 'invoice', 'observation', 'cancellation', 'start', 'end', 'due', 'other'];
const BLANKS: [BlankMeaning, string][] = [['unknown', 'unknown'], ['unavailable', 'unavailable'], ['notApplicable', 'not applicable'], ['notYetOccurred', 'not yet happened'], ['zero', 'zero']];
const AGGS: [AggregationRule, string][] = [['sum', 'add up'], ['avg', 'average'], ['weightedAvg', 'weighted average'], ['last', 'latest value (a level)'], ['none', 'never summarise']];
const DIRS: [Direction, string][] = [['higher', 'higher is better'], ['lower', 'lower is better'], ['neither', 'neither']];
const PARTS: [MetricPart['agg'], string][] = [['countDistinct', 'number of different'], ['rows', 'number of rows'], ['sum', 'total'], ['avg', 'average'], ['min', 'lowest'], ['max', 'highest']];

function commit(label: string, fn: (wb: Workbook) => Workbook): boolean {
  try { useStore.getState().commit(label, fn); return true; } catch (e) { useStore.getState().toast((e as Error).message, 'error'); return false; }
}

const input = 'h-8 rounded-md border border-slate-300 px-2 text-sm text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/40';

function Pick<T extends string>({ label, value, options, onChange }: { label: string; value?: T; options: [T, string][] | T[]; onChange: (v: T | undefined) => void }) {
  const opts = options.map(o => (Array.isArray(o) ? o : [o, o])) as [T, string][];
  return <label className="flex flex-col text-xs text-slate-500">{label}
    <select className={cx(input, 'mt-0.5')} value={value ?? ''} onChange={e => onChange((e.target.value || undefined) as T | undefined)}>
      <option value="">not set</option>
      {opts.map(([v, l]) => <option key={v} value={v}>{l}</option>)}
    </select>
  </label>;
}

function Text({ label, value, onSave, placeholder, wide }: { label: string; value?: string; onSave: (v: string) => void; placeholder?: string; wide?: boolean }) {
  const [v, setV] = useState(value ?? '');
  return <label className={cx('flex flex-col text-xs text-slate-500', wide ? 'min-w-[220px] flex-1' : 'w-44')}>{label}
    <input className={cx(input, 'mt-0.5')} value={v} placeholder={placeholder} onChange={e => setV(e.target.value)} onBlur={() => { if (v !== (value ?? '')) onSave(v); }} />
  </label>;
}

function TablesTab({ table }: { table: string }) {
  const wb = useStore(s => s.wb), model = useStore(s => s.model);
  const t = wb.tables.find(x => x.name === table);
  const def = (t && definitionsOf(wb).tables?.[t.id]) ?? {};
  const suggestion = useMemo(() => suggestTable(model, table), [model, table]);
  const keyCheck = def.key?.length ? checkKey(model, table, def.key) : null;
  const headers = (t && model.dataset(t.id)?.headers) ?? [];
  const set = (patch: Partial<TableDefinition>) => commit('Change table definition', w => setTableDefinition(w, table, patch));
  return <div className="space-y-3" key={table}>
    <div className="flex flex-wrap gap-2">
      <Text wide label="One row is" value={def.grain} placeholder="one account in one billing month" onSave={v => set({ grain: v || undefined })} />
      <Text label="Key columns (comma separated)" value={def.key?.join(', ')} onSave={v => set({ key: v.split(',').map(x => x.trim()).filter(Boolean) })} />
      <Pick label="Reporting date" value={def.reportingDate} options={headers.filter((_, i) => model.dataset(t!.id)?.types[i] === 'date')} onChange={v => set({ reportingDate: v })} />
      <Text wide label="Source" value={def.source} placeholder="CRM export, 1 Oct 2025" onSave={v => set({ source: v || undefined })} />
    </div>
    {keyCheck && <p className={cx('text-sm', keyCheck.ok ? 'text-emerald-700' : 'text-amber-700')}>Key check: {keyCheck.note}</p>}
    {suggestion && (suggestion.definition.grain || suggestion.why.length > 0) && <div className="rounded border border-dashed border-slate-300 p-2 text-sm">
      <p className="font-medium text-slate-700">Suggested from the data (not used until you accept it)</p>
      {suggestion.definition.grain && <p>One row is {suggestion.definition.grain}; key {suggestion.definition.key?.join(' + ')}.</p>}
      <ul className="list-disc pl-5 text-slate-600">{suggestion.why.map((w, i) => <li key={i}>{w}</li>)}</ul>
      <Btn size="sm" variant="ghost" onClick={() => commit('Accept suggested definition', w => {
        const s = suggestion.definition, cols = { ...(s.columns ?? {}), ...(def.columns ?? {}) };
        return setTableDefinition(w, table, { grain: def.grain ?? s.grain, key: def.key ?? s.key, reportingDate: def.reportingDate ?? s.reportingDate, columns: cols });
      })}><Check className="h-3.5 w-3.5" />Accept (keeps anything you already set)</Btn>
    </div>}
  </div>;
}

function ColumnsTab({ table }: { table: string }) {
  const wb = useStore(s => s.wb), model = useStore(s => s.model);
  const t = wb.tables.find(x => x.name === table);
  const ds = t ? model.dataset(t.id) : null;
  const cols = (t && definitionsOf(wb).tables?.[t.id]?.columns) ?? {};
  if (!ds) return <p className="text-sm text-slate-500">This table has no rows loaded.</p>;
  return <ul className="divide-y divide-slate-100" key={table}>
    {ds.headers.map((h, i) => {
      const d = cols[h] ?? {};
      const set = (patch: Record<string, unknown>) => commit('Change column definition', w => setColumnDefinition(w, table, h, patch));
      const type = ds.types[i];
      return <li key={h} className="py-2">
        <p className="text-sm font-medium text-slate-800">{h} <span className="text-xs font-normal text-slate-500">{type}</span></p>
        <div className="mt-1 flex flex-wrap gap-2">
          {type === 'date' ? <Pick label="This date is the" value={d.dateRole} options={ROLES} onChange={v => set({ dateRole: v })} /> : <>
            <Pick label="Unit" value={d.unit} options={UNITS} onChange={v => set({ unit: v })} />
            {d.unit === 'money' && <Text label="Currency (code)" value={d.currency?.code} placeholder="INR" onSave={v => set({ currency: v ? { ...(d.currency ?? {}), code: v.toUpperCase() } : undefined })} />}
            <Pick label="Summarise by" value={d.aggregation} options={AGGS} onChange={v => set({ aggregation: v })} />
            {d.aggregation === 'weightedAvg' && <Pick label="Weighted by" value={d.weightBy} options={ds.headers.filter(x => x !== h)} onChange={v => set({ weightBy: v })} />}
            <Pick label="Which way is good" value={d.direction} options={DIRS} onChange={v => set({ direction: v })} />
          </>}
          <Pick label="A blank means" value={d.blanks} options={BLANKS} onChange={v => set({ blanks: v })} />
        </div>
      </li>;
    })}
  </ul>;
}

function MetricsTab({ table }: { table: string }) {
  const wb = useStore(s => s.wb), model = useStore(s => s.model);
  const metrics = definitionsOf(wb).metrics ?? [];
  const t = wb.tables.find(x => x.name === table);
  const headers = (t && model.dataset(t.id)?.headers) ?? [];
  const [name, setName] = useState(''), [aliases, setAliases] = useState('');
  const [num, setNum] = useState<MetricPart>({ agg: 'countDistinct' }), [den, setDen] = useState<MetricPart | undefined>(undefined);
  const [filter, setFilter] = useState({ column: '', value: '' }), [percent, setPercent] = useState(false), [timeBasis, setTimeBasis] = useState('');
  const part = (p: MetricPart, set: (p: MetricPart) => void, label: string) => <div className="flex flex-wrap items-end gap-2">
    <Pick label={label} value={p.agg} options={PARTS} onChange={v => set({ ...p, agg: v ?? 'rows' })} />
    {p.agg !== 'rows' && <Pick label="of" value={p.column} options={headers} onChange={v => set({ ...p, column: v })} />}
  </div>;
  const add = () => commit('Save metric definition', w => saveMetric(w, {
    name, table, numerator: { ...num, ...(filter.column && filter.value ? { filters: [{ column: filter.column, op: 'eq', value: filter.value }] } : {}) },
    ...(den ? { denominator: den } : {}), percent, ...(timeBasis ? { timeBasis } : {}),
    aliases: aliases.split(',').map(x => x.trim()).filter(Boolean),
  })) && setName('');
  return <div className="space-y-3">
    <ul className="divide-y divide-slate-100 rounded border border-slate-200">
      {!metrics.length && <li className="px-3 py-2 text-sm text-slate-500">No metrics defined yet. A metric such as "Churn rate" is not worked out until it is defined here or its meaning is chosen when asked.</li>}
      {metrics.map(m => <li key={m.name} className="flex items-center gap-2 px-3 py-2 text-sm">
        <div className="min-w-0 flex-1"><p className="font-medium">{m.name}{m.aliases?.length ? <span className="font-normal text-slate-500"> (also: {m.aliases.join(', ')})</span> : null}</p><p className="text-xs text-slate-500">{describeMetric(m)}</p></div>
        <Btn size="sm" variant="ghost" aria-label={`Delete ${m.name}`} onClick={() => commit('Remove metric definition', w => removeMetric(w, m.name))}><Trash2 className="h-3.5 w-3.5" /></Btn>
      </li>)}
    </ul>
    <div className="space-y-2 rounded border border-slate-200 p-2">
      <p className="text-sm font-medium">New metric on {table}</p>
      <div className="flex flex-wrap gap-2">
        <label className="flex flex-col text-xs text-slate-500">Name<input className={cx(input, 'mt-0.5')} value={name} onChange={e => setName(e.target.value)} placeholder="Churn rate" /></label>
        <label className="flex flex-col text-xs text-slate-500">Also called<input className={cx(input, 'mt-0.5')} value={aliases} onChange={e => setAliases(e.target.value)} placeholder="attrition, logo churn" /></label>
      </div>
      {part(num, setNum, 'Numerator')}
      <div className="flex flex-wrap gap-2">
        <Pick label="Counting only rows where" value={filter.column || undefined} options={headers} onChange={v => setFilter(f => ({ ...f, column: v ?? '' }))} />
        <label className="flex flex-col text-xs text-slate-500">is<input className={cx(input, 'mt-0.5')} value={filter.value} onChange={e => setFilter(f => ({ ...f, value: e.target.value }))} placeholder="Cancelled" /></label>
      </div>
      <label className="flex items-center gap-1 text-sm"><input type="checkbox" checked={!!den} onChange={e => setDen(e.target.checked ? { agg: 'countDistinct' } : undefined)} />Divide by</label>
      {den && part(den, setDen, 'Denominator')}
      <div className="flex flex-wrap items-end gap-2">
        <Pick label="Dated by" value={timeBasis || undefined} options={headers} onChange={v => setTimeBasis(v ?? '')} />
        <label className="flex items-center gap-1 text-sm"><input type="checkbox" checked={percent} onChange={e => setPercent(e.target.checked)} />Show as a percentage</label>
        <Btn size="sm" disabled={!name.trim()} onClick={add}>Save metric</Btn>
      </div>
    </div>
  </div>;
}

function WordsTab() {
  const wb = useStore(s => s.wb);
  const terms = definitionsOf(wb).terms ?? [];
  const [phrase, setPhrase] = useState(''), [means, setMeans] = useState('');
  return <div className="space-y-3">
    <ul className="divide-y divide-slate-100 rounded border border-slate-200">
      {!terms.length && <li className="px-3 py-2 text-sm text-slate-500">No words yet. Add your own words for columns and values ("bookings" means Billed), or keep one when MeeBI asks which column you meant.</li>}
      {terms.map(t => <li key={t.phrase} className="flex items-center gap-2 px-3 py-2 text-sm">
        <span className="flex-1">"{t.phrase}" means <b>{t.means}</b>{t.source === 'correction' ? <span className="text-xs text-slate-500"> (kept from an answer you chose)</span> : null}</span>
        <Btn size="sm" variant="ghost" aria-label={`Delete ${t.phrase}`} onClick={() => commit('Remove word', w => removeTerm(w, t.phrase))}><Trash2 className="h-3.5 w-3.5" /></Btn>
      </li>)}
    </ul>
    <form className="flex flex-wrap items-end gap-2" onSubmit={e => { e.preventDefault(); if (commit('Add word', w => setTerm(w, { phrase, means, source: 'person' }))) { setPhrase(''); setMeans(''); } }}>
      <label className="flex flex-col text-xs text-slate-500">When I say<input className={cx(input, 'mt-0.5')} value={phrase} onChange={e => setPhrase(e.target.value)} placeholder="bookings" /></label>
      <label className="flex flex-col text-xs text-slate-500">I mean<input className={cx(input, 'mt-0.5')} value={means} onChange={e => setMeans(e.target.value)} placeholder="Billed" /></label>
      <Btn size="sm" type="submit" disabled={!phrase.trim() || !means.trim()}>Add</Btn>
    </form>
  </div>;
}

function ChecksTab() {
  const model = useStore(s => s.model), wb = useStore(s => s.wb);
  const rels = useMemo(() => checkRelationships(model), [model]);
  const keys = wb.tables.map(t => ({ t, key: definitionsOf(wb).tables?.[t.id]?.key })).filter(x => x.key?.length).map(x => checkKey(model, x.t.name, x.key!));
  return <div className="space-y-3 text-sm">
    <div><p className="font-medium">Keys you defined</p>
      {!keys.length ? <p className="text-slate-500">No keys defined yet (set them under Tables).</p> : <ul className="list-disc pl-5">{keys.map(k => <li key={k.table} className={k.ok ? 'text-emerald-700' : 'text-amber-700'}>{k.table}: {k.note}</li>)}</ul>}
    </div>
    <div><p className="font-medium">Relationships</p>
      {!rels.length ? <p className="text-slate-500">There are no relationships.</p> : <ul className="space-y-1">{rels.map(r => <li key={`${r.from}${r.to}`}><b>{r.from} → {r.to}</b> ({r.cardinality}): {r.notes.join(' ')}</li>)}</ul>}
    </div>
  </div>;
}

export function DefinitionsDialog({ onClose }: { onClose: () => void }) {
  const tables = useStore(s => s.wb.tables);
  const [tab, setTab] = useState<Tab>('tables');
  const [table, setTable] = useState(tables[0]?.name ?? '');
  const needsTable = tab === 'tables' || tab === 'columns' || tab === 'metrics';
  return <Modal title="Business definitions" onClose={onClose} width={760}>
    <p className="mb-2 text-sm text-slate-600">Say once what the data means. Ask, tasks, briefs and macros read requests through these definitions. MeeBI asks rather than guessing when something is not defined.</p>
    <div className="mb-3 flex flex-wrap gap-1 border-b border-slate-200" role="tablist">
      {TABS.map(([k, l]) => <button key={k} type="button" role="tab" aria-selected={tab === k} onClick={() => setTab(k)} className={cx('-mb-px border-b-2 px-3 py-1.5 text-sm', tab === k ? 'border-blue-600 text-blue-700' : 'border-transparent text-slate-600 hover:text-slate-900')}>{l}</button>)}
    </div>
    {needsTable && (tables.length ? <label className="mb-3 flex items-center gap-2 text-sm">Table
      <select className={input} value={table} onChange={e => setTable(e.target.value)}>{tables.map(t => <option key={t.id} value={t.name}>{t.name}</option>)}</select>
    </label> : <p className="text-sm text-slate-500">Load a table first.</p>)}
    <div className="max-h-[60vh] overflow-y-auto">
      {tab === 'tables' && table && <TablesTab table={table} />}
      {tab === 'columns' && table && <ColumnsTab table={table} />}
      {tab === 'metrics' && table && <MetricsTab table={table} />}
      {tab === 'words' && <WordsTab />}
      {tab === 'checks' && <ChecksTab />}
    </div>
  </Modal>;
}
