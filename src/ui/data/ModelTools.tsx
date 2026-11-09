// Data model tools: the calendar (date) table builder with fiscal years, and
// calculation groups (items such as YTD or YoY % written once for every measure).

import { useMemo, useState } from 'react';
import { create } from 'zustand';
import { ArrowUp, CalendarDays, Layers, Plus, Trash2, Wand2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { isError, type CalcGroup, type CalcItem } from '../../engine/types';
import { modelDateRange, wholeYears, dateColumns, yearEndText, fiscalStart } from '../../engine/calendar';
import { formatValue } from '../../engine/format';
import { newId } from '../../engine/address';
import { daxColumn } from '../../io/powerbi';
import { Btn, Checkbox, Field, Modal, Select, TextInput, cx, EmptyState } from '../common';
import { askConfirm } from '../ask';
import { DaxEditor } from './DaxEditor';

/** Which Data view tab is open, and whether the calendar dialog is up (the ribbon opens these too). */
export type DataTab = 'tables' | 'relationships' | 'measures' | 'calcGroups' | 'query' | 'customFormula' | 'lineage';
interface DataNav {
  tab: DataTab; calendar: boolean;
  /** the table to show on the Tables tab (set when another view opens a table) */
  table?: string;
  /** the lineage item to select when the Lineage tab opens */
  focus?: string;
  set(p: Partial<Omit<DataNav, 'set'>>): void;
}
export const useDataNav = create<DataNav>(set => ({
  tab: 'tables', calendar: false, set: p => set(p),
}));

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
export const fiscalLabel = (start: number) => (start === 1 ? 'January to December' : `${MONTHS[start - 1]} to ${MONTHS[(start + 10) % 12]}`);
const dmy = (serial: number) => formatValue(serial, 'dd-mm-yyyy').text;

export function CalendarDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const existing = wb.tables.find(t => t.dateTable);
  const [start, setStart] = useState(existing?.dateTable?.fiscalYearStart ?? fiscalStart(wb));
  const [link, setLink] = useState(true);
  const range = useMemo(() => modelDateRange(model), [model, wb]);
  const span = range ? wholeYears(range[0], range[1], start) : null;
  const cols = useMemo(() => dateColumns(model, existing?.id), [model, wb, existing?.id]);
  const tname = (id: string) => wb.tables.find(t => t.id === id)?.name ?? '?';
  const linked = (tid: string, col: string) => !!existing && wb.relationships.some(r => r.fromTable === tid && r.toTable === existing.id && r.fromColumn.toLowerCase() === col.toLowerCase());
  const build = () => {
    const t = useStore.getState().buildCalendar({ fiscalYearStart: start, link });
    if (t) { useStore.getState().toast(`${existing ? 'Updated' : 'Created'} the ${t.name} table: ${t.endRow} days, fiscal year ${fiscalLabel(start)}.`, 'success'); onClose(); }
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><CalendarDays className="h-4 w-4 text-emerald-600" />{existing ? 'Update calendar table' : 'Calendar table'}</span>} onClose={onClose} width={560}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!range} onClick={build}>{existing ? 'Update calendar' : 'Create calendar'}</Btn></>}>
      <p className="mb-3 text-sm text-slate-600">One row per day across every date in your tables, in whole fiscal years, with Year, Quarter, Month, MonthName, MonthNumber, WeekNumber, DayOfWeek, WeekdayName, FiscalYear, FiscalQuarter and FiscalMonthNumber. It is marked as the date table, so time intelligence such as <code>TOTALYTD</code> and <code>SAMEPERIODLASTYEAR</code> works on it.</p>
      <Field label="Fiscal year starts in" hint={`Fiscal year ${fiscalLabel(start)}. It is named by the year it ends in, so FY${new Date().getFullYear() + (start > 1 ? 1 : 0)} ends in ${start > 1 ? MONTHS[(start + 10) % 12] + ' ' : ''}${new Date().getFullYear() + (start > 1 ? 1 : 0)}. This is the workbook's fiscal year setting.`}>
        <Select value={String(start)} onChange={v => setStart(Number(v))} options={MONTHS.map((m, i) => ({ value: String(i + 1), label: `${m} (${fiscalLabel(i + 1)})` }))} />
      </Field>
      <div className="mt-3 rounded-md bg-slate-50 px-3 py-2 text-sm">
        {span ? <>Dates <b>{dmy(span[0])}</b> to <b>{dmy(span[1])}</b>, {(span[1] - span[0] + 1).toLocaleString()} days.</> : <span className="text-amber-700">No date columns found yet. Add a table with a date column first.</span>}
      </div>
      {cols.length > 0 && (
        <div className="mt-3">
          <Checkbox checked={link} onChange={setLink} label="Link the date columns to the calendar" />
          <ul className="ml-6 mt-1 space-y-0.5 text-xs text-slate-600">
            {cols.map((c, i) => {
              const firstOfTable = cols.findIndex(x => x.table === c.table) === i;
              return <li key={c.table + c.column}><span className="font-mono">{tname(c.table)}[{c.column}]</span> {linked(c.table, c.column) ? 'already linked' : firstOfTable ? 'active' : 'inactive (role-playing, use USERELATIONSHIP)'}</li>;
            })}
          </ul>
        </div>
      )}
    </Modal>
  );
}

// ── Calculation groups ──────────────────────────────────────────────────

/** The usual time-intelligence items, on the calendar's Date column (or the first date column) with the fiscal year end. */
function timeItems(dateRef: string, yearEnd: string): CalcItem[] {
  const ye = yearEnd === '12-31' ? '' : `, "${yearEnd}"`;
  const mk = (name: string, formula: string, format?: string): CalcItem => ({ id: newId('ci'), name, formula, ...(format ? { format } : {}) });
  return [
    mk('Current', 'SELECTEDMEASURE()'),
    mk('MTD', `CALCULATE(SELECTEDMEASURE(), DATESMTD(${dateRef}))`),
    mk('QTD', `CALCULATE(SELECTEDMEASURE(), DATESQTD(${dateRef}))`),
    mk('YTD', `CALCULATE(SELECTEDMEASURE(), DATESYTD(${dateRef}${ye}))`),
    mk('Last year', `CALCULATE(SELECTEDMEASURE(), SAMEPERIODLASTYEAR(${dateRef}))`),
    mk('YoY', `VAR prev = CALCULATE(SELECTEDMEASURE(), SAMEPERIODLASTYEAR(${dateRef}))\nRETURN IF(ISBLANK(prev), BLANK(), SELECTEDMEASURE() - prev)`),
    mk('YoY %', `VAR prev = CALCULATE(SELECTEDMEASURE(), SAMEPERIODLASTYEAR(${dateRef}))\nRETURN DIVIDE(SELECTEDMEASURE() - prev, prev)`, '0.0%'),
    mk('MoM %', `VAR prev = CALCULATE(SELECTEDMEASURE(), DATEADD(${dateRef}, -1, MONTH))\nRETURN DIVIDE(SELECTEDMEASURE() - prev, prev)`, '0.0%'),
  ];
}

export function CalcGroupsPanel() {
  const groups = useStore(s => s.wb.calcGroups) ?? [];
  const [selId, setSelId] = useState<string | undefined>(groups[0]?.id);
  const sel = groups.find(g => g.id === selId) ?? groups[0];
  const s = useStore.getState;
  const dateRef = () => {
    const { wb, model } = s();
    const cal = wb.tables.find(t => t.dateTable);
    if (cal) return daxColumn(cal.name, cal.dateTable!.column);
    const d = dateColumns(model)[0];
    return d ? daxColumn(wb.tables.find(t => t.id === d.table)!.name, d.column) : 'Calendar[Date]';
  };
  const addTime = () => {
    const taken = new Set(groups.map(g => g.name.toLowerCase()));
    let name = 'Time Calcs', i = 2;
    while (taken.has(name.toLowerCase())) name = `Time Calcs ${i++}`;
    const g = s().addCalcGroup({ name, items: timeItems(dateRef(), yearEndText(fiscalStart(s().wb))) });
    setSelId(g.id);
  };
  const addBlank = () => {
    const taken = new Set(groups.map(g => g.name.toLowerCase()));
    let name = 'Calculation group', i = 2;
    while (taken.has(name.toLowerCase())) name = `Calculation group ${i++}`;
    const g = s().addCalcGroup({ name, items: [{ id: newId('ci'), name: 'Current', formula: 'SELECTEDMEASURE()' }] });
    setSelId(g.id);
  };
  return (
    <div className="flex min-h-0 flex-1 flex-col md:flex-row">
      <aside className="max-h-48 w-full shrink-0 overflow-auto border-b border-slate-200 bg-slate-50 p-2 md:max-h-none md:w-64 md:border-b-0 md:border-r">
        <Btn size="sm" variant="primary" className="mb-1 w-full" onClick={addTime}><Wand2 className="h-3.5 w-3.5" />Time intelligence set</Btn>
        <Btn size="sm" className="mb-2 w-full" onClick={addBlank}><Plus className="h-3.5 w-3.5" />Blank group</Btn>
        {groups.map(g => (
          <button type="button" key={g.id} onClick={() => setSelId(g.id)} className={cx('mb-0.5 flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-left text-sm', g.id === sel?.id ? 'bg-blue-600 text-white' : 'text-slate-700 hover:bg-slate-200/70')}>
            <Layers className="h-3.5 w-3.5 shrink-0" /><span className="flex-1 truncate">{g.name}</span><span className={cx('text-xs', g.id === sel?.id ? 'text-blue-100' : 'text-slate-400')}>{g.items.length}</span>
          </button>
        ))}
        <p className="mt-3 px-2 text-[11px] text-slate-500">A calculation group holds items like YTD or YoY % written once with <code>SELECTEDMEASURE()</code>. Apply them to any measure from a visual's value menu (Show as), or in DAX with <code>CALCULATE([Sales], 'Time Calcs'[Name] = "YTD")</code>.</p>
      </aside>
      {sel ? <CalcGroupEditor key={sel.id} group={sel} onDeleted={() => setSelId(groups.find(g => g.id !== sel.id)?.id)} />
        : <div className="flex flex-1 items-center justify-center p-6"><EmptyState icon={<Layers className="h-6 w-6" />} title="No calculation groups yet" action={<Btn variant="primary" onClick={addTime}><Wand2 className="h-4 w-4" />Make the time intelligence set</Btn>}>One click adds Current, MTD, QTD, YTD, Last year, YoY, YoY % and MoM % for every measure, using your calendar and fiscal year.</EmptyState></div>}
    </div>
  );
}

function CalcGroupEditor({ group, onDeleted }: { group: CalcGroup; onDeleted: () => void }) {
  const measures = useStore(s => s.wb.measures);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const s = useStore.getState;
  const [measureId, setMeasureId] = useState(measures[0]?.id ?? '');
  const [open, setOpen] = useState<string | undefined>(group.items[0]?.id);
  const update = (p: Partial<CalcGroup>) => s().updateCalcGroup(group.id, p);
  const setItem = (id: string, p: Partial<CalcItem>) => update({ items: group.items.map(i => (i.id === id ? { ...i, ...p } : i)) });
  const results = useMemo(() => new Map(group.items.map(i => [i.id, measureId ? model.fieldValue({ measure: measureId, calcItem: i.id }, []) : null])), [group, measureId, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const clash = s().wb.tables.some(t => t.name.toLowerCase() === group.name.trim().toLowerCase()) || (s().wb.calcGroups ?? []).some(g => g.id !== group.id && g.name.toLowerCase() === group.name.trim().toLowerCase());
  return (
    <div className="min-w-0 flex-1 overflow-auto p-3 sm:p-5">
      <div className="grid max-w-3xl gap-3 sm:grid-cols-[1fr_140px_auto]">
        <Field label="Group name (used like a table in DAX)"><TextInput value={group.name} onChange={e => update({ name: e.target.value })} /></Field>
        <Field label="Precedence" hint="Higher applies first"><TextInput type="number" value={group.precedence ?? 0} onChange={e => update({ precedence: Number(e.target.value) || 0 })} /></Field>
        <Btn variant="ghost" className="self-start text-red-600 sm:mt-5" onClick={async () => { if (await askConfirm(`Delete calculation group "${group.name}"?`)) { s().deleteCalcGroup(group.id); onDeleted(); } }}><Trash2 className="h-4 w-4" />Delete</Btn>
      </div>
      {clash && <p className="mt-1 text-xs text-red-600">A table or another group already has this name.</p>}
      <div className="mt-4 flex max-w-3xl flex-wrap items-center gap-2 text-sm">
        <span className="text-slate-600">Try the items on</span>
        <Select value={measureId} onChange={setMeasureId} placeholder={measures.length ? undefined : 'No measures yet'} options={measures.map(m => ({ value: m.id, label: m.name }))} className="w-56" />
        <span className="text-xs text-slate-500">(whole data, no filters)</span>
      </div>
      <div className="mt-3 max-w-3xl space-y-2">
        {group.items.map((it, idx) => {
          const v = results.get(it.id) ?? null;
          const fmt = it.format || measures.find(m => m.id === measureId)?.format || '#,##0.##';
          return (
            <div key={it.id} className="rounded-lg border border-slate-200 bg-white">
              <div className="flex items-center gap-2 px-3 py-2">
                <button type="button" className="flex-1 truncate text-left text-sm font-medium text-slate-800" onClick={() => setOpen(open === it.id ? undefined : it.id)}>{it.name || '(unnamed)'}</button>
                <span className={cx('text-sm tabular-nums', isError(v) ? 'text-red-600' : 'text-slate-600')}>{measureId ? formatValue(v, fmt).text || '(blank)' : ''}</span>
                <button type="button" disabled={idx === 0} className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-30" aria-label="Move up" title="Move up" onClick={() => { const n = [...group.items]; [n[idx - 1], n[idx]] = [n[idx], n[idx - 1]]; update({ items: n }); }}><ArrowUp className="h-3.5 w-3.5" /></button>
                <button type="button" className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600" aria-label="Delete item" onClick={() => update({ items: group.items.filter(x => x.id !== it.id) })}><Trash2 className="h-3.5 w-3.5" /></button>
              </div>
              {open === it.id && (
                <div className="border-t border-slate-100 p-3">
                  <div className="mb-2 grid gap-2 sm:grid-cols-2">
                    <Field label="Item name"><TextInput value={it.name} onChange={e => setItem(it.id, { name: e.target.value })} /></Field>
                    <Field label="Format">
                      <Select value={it.format ?? ''} onChange={v => setItem(it.id, { format: v || undefined })} options={[{ value: '', label: "The measure's own format" }, { value: '0.0%', label: 'Percentage' }, { value: '#,##0', label: 'Whole number' }, { value: '#,##0.00', label: 'Decimal' }]} />
                    </Field>
                  </div>
                  <DaxEditor value={it.formula} onChange={f => setItem(it.id, { formula: f })} rows={3} label={`Formula for ${it.name}`} />
                  {isError(v) && v.detail && <p className="mt-1 text-xs text-red-700">{v.detail}</p>}
                </div>
              )}
            </div>
          );
        })}
        <Btn size="sm" onClick={() => { const id = newId('ci'); update({ items: [...group.items, { id, name: `Item ${group.items.length + 1}`, formula: 'SELECTEDMEASURE()' }] }); setOpen(id); }}><Plus className="h-3.5 w-3.5" />Add item</Btn>
      </div>
    </div>
  );
}
