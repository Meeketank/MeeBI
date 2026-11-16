// Automation UI: Data Doctor (find & fix data problems), refreshing a table
// from a new file with its recorded steps replayed, the applied-steps list,
// and data alerts that watch numbers and notify when a threshold is crossed.

import { useEffect, useMemo, useRef, useState } from 'react';
import { Stethoscope, Check, Wand2, RefreshCw, Bell, BellRing, Trash2, Plus, ListOrdered, Play, X, Globe } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, EmptyState, Select, TextInput, Field, cx } from '../common';
import { diagnose, fixOrder, type DoctorIssue } from '../../engine/doctor';
import { pickFile, SPREADSHEET_ACCEPT } from '../shell/fileActions';
import { importFileInBackground } from '../../io/importAsync';
import type { DataAlert, RecipeStep, FieldRef, Raw } from '../../engine/types';
import { newId } from '../../engine/address';
import { formatValue } from '../../engine/format';
import { fetchWebGrid, nameFromUrl } from '../../io/web';
import { typeGrid, detectDateOrder } from '../../io/csv';
import { nextFrame } from '../shell/Loading';
import { detectTables } from '../../io/detect';
import { createTable, usedExtent } from '../../engine/workbook';
import type { DashboardPlan } from '../../engine/recommend';
import type { PilotAnswers } from '../../engine/autopilotPlan';

// ── Data Doctor ──────────────────────────────────────────────────────────

const SEV = { high: 'bg-red-50 text-red-700 ring-red-200', medium: 'bg-amber-50 text-amber-800 ring-amber-200', low: 'bg-slate-100 text-slate-600 ring-slate-200' };

export function DoctorDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const issues = useMemo(() => diagnose(wb, model), [wb, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const [fixed, setFixed] = useState(0);
  const fix = (i: DoctorIssue) => { const n = useStore.getState().applyStep(i.tableId, i.fix); setFixed(f => f + 1); useStore.getState().toast(`${i.fixLabel}: ${n.toLocaleString()} ${i.kind === 'duplicates' || i.kind === 'blankRows' ? 'rows removed' : 'cells fixed'}.`, 'success'); };
  const fixAll = () => {
    let n = 0;
    for (const i of fixOrder(diagnose(useStore.getState().wb, useStore.getState().model))) { useStore.getState().applyStep(i.tableId, i.fix); n++; }
    setFixed(f => f + n);
    useStore.getState().toast(`Fixed ${n} problem${n === 1 ? '' : 's'}. The steps are saved, so refreshing the data repeats them automatically.`, 'success');
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><Stethoscope className="h-4 w-4 text-emerald-600" />Data Doctor</span>} onClose={onClose} width={760}
      footer={<><span className="mr-auto self-center text-xs text-slate-500">{fixed ? `${fixed} fixed · undo with Ctrl+Z` : 'Every fix can be undone.'}</span><Btn onClick={onClose}>Close</Btn>{issues.length > 0 && <Btn variant="primary" onClick={fixAll}><Wand2 className="h-4 w-4" />Fix all {issues.length}</Btn>}</>}>
      {!issues.length ? (
        <EmptyState icon={<Check className="h-6 w-6 text-emerald-600" />} title={wb.tables.length ? 'Your data looks clean' : 'No tables yet'}>
          {wb.tables.length ? `Checked ${wb.tables.length} table${wb.tables.length > 1 ? 's' : ''} for extra spaces, numbers or dates stored as text, inconsistent spellings, duplicates and empty rows.` : 'Import data or create a table to check it.'}
        </EmptyState>
      ) : (
        <ul className="space-y-2">
          {issues.map((i, k) => (
            <li key={i.id} className="anim-rise flex items-start gap-3 rounded-lg border border-slate-200 bg-white p-3" style={{ animationDelay: `${k * 30}ms`, animationFillMode: 'backwards' }}>
              <span className={cx('mt-0.5 shrink-0 rounded-full px-2 py-0.5 text-[10px] font-semibold uppercase ring-1', SEV[i.severity])}>{i.severity}</span>
              <div className="min-w-0 flex-1">
                <div className="font-medium text-slate-900">{i.title}</div>
                <div className="text-sm text-slate-600">{i.detail}</div>
                <div className="mt-0.5 text-xs text-slate-400">{i.table}{i.column ? ` › ${i.column}` : ''}</div>
              </div>
              <Btn size="sm" onClick={() => fix(i)}>{i.fixLabel}</Btn>
            </li>
          ))}
        </ul>
      )}
    </Modal>
  );
}

/** After data is imported, check it quietly and offer the Doctor if something is off. */
let autopilotAt = 0;
export function checkDataQuietly(addTo?: (count: number) => boolean) {
  if (autopilotAt && performance.now() - autopilotAt < 8000) return;   // Autopilot already handled it
  const s = useStore.getState();
  const issues = diagnose(s.wb, s.model).filter(i => i.severity !== 'low');
  // the message about the file that just opened takes it, so the screen doesn't fill with messages
  if (issues.length && addTo?.(issues.length)) return;
  if (issues.length) s.toast(`Data Doctor found ${issues.length} thing${issues.length > 1 ? 's' : ''} to clean up (e.g. ${issues[0].title.toLowerCase()}).`, 'info', { label: 'Review', run: () => useUi.getState().open('doctor') });
}

// ── Recipes: applied steps + refresh from file ───────────────────────────

export function describeStep(st: RecipeStep): string {
  switch (st.kind) {
    case 'transform': return { trim: 'Trim spaces in', clean: 'Clean text in', upper: 'UPPERCASE', lower: 'lowercase', proper: 'Proper Case', toNumber: 'Convert to numbers:', toDate: 'Convert to dates:', toText: 'Convert to text:', fillDown: 'Fill down', replace: `Replace "${st.arg?.find}" with "${st.arg?.replace}" in` }[st.op] + ' ' + st.column;
    case 'unify': return `Unify spellings in ${st.column}`;
    case 'calc': return `Add column ${st.name} = ${st.formula.replace(/^=/, '')}`;
    case 'dedupe': return 'Remove duplicate rows';
    case 'dropBlankRows': return 'Remove empty rows';
  }
}

/** Replace a table's data with the matching sheet of a new file, then replay its steps. */
export async function refreshTableFromFile(tableId: string) {
  const s = useStore.getState();
  const t = s.wb.tables.find(x => x.id === tableId);
  if (!t) return;
  const file = await pickFile(SPREADSHEET_ACCEPT);
  if (!file) return;
  const info = s.engine.tableInfo(t)!;
  const res = await importFileInBackground(file, s.wb.settings.dateOrder);
  // pick the sheet whose header row best matches the table's columns
  let best: { rows: Raw[][]; headers: string[]; score: number } | null = null;
  for (const sh of res.sheets) {
    for (let hr = 0; hr < Math.min(10, sh.rows.length); hr++) {
      const headers = (sh.rows[hr] ?? []).map(v => String(v ?? '').trim());
      const score = info.headers.filter(h => headers.some(x => x.toLowerCase() === h.toLowerCase())).length;
      if (!best || score > best.score) best = { rows: sh.rows.slice(hr + 1).filter(r => r && r.some(v => v !== null && v !== '')), headers, score };
    }
  }
  if (!best || best.score < Math.ceil(info.headers.length / 2)) { s.toast(`${file.name} doesn't have the columns of ${t.name} (${info.headers.slice(0, 4).join(', ')}…).`, 'error'); return; }
  const steps = s.wb.recipes?.[tableId]?.length ?? 0;
  const r = s.refreshTable(tableId, best.rows, best.headers);
  s.toast(`Refreshed ${t.name} from ${file.name}: ${r.rows.toLocaleString()} rows${steps ? `, ${steps} saved step${steps > 1 ? 's' : ''} replayed` : ''}. Reports and pivots are up to date.${r.missing.length ? ` Missing columns: ${r.missing.join(', ')}.` : ''}`, r.missing.length ? 'info' : 'success');
}

export function RecipePanel({ tableId }: { tableId: string }) {
  const steps = useStore(s => s.wb.recipes?.[tableId]);
  if (!steps?.length) return null;
  const remove = (i: number) => useStore.getState().commit('Remove step', w => ({ ...w, recipes: { ...w.recipes, [tableId]: (w.recipes?.[tableId] ?? []).filter((_, k) => k !== i) } }));
  return (
    <div className="mb-4 rounded-xl border border-slate-200 bg-white p-3">
      <div className="mb-2 flex items-center gap-2">
        <ListOrdered className="h-4 w-4 text-slate-500" />
        <span className="text-sm font-semibold text-slate-800">Applied steps</span>
        <span className="text-xs text-slate-500">repeated automatically when you refresh this table</span>
        <div className="flex-1" />
        <Btn size="sm" variant="ghost" onClick={() => { const n = useStore.getState().replayRecipe(tableId); useStore.getState().toast(n ? `Replayed: ${n} changes.` : 'Nothing to change. The data is already clean.', 'success'); }}><Play className="h-3.5 w-3.5" />Run again</Btn>
      </div>
      <ol className="space-y-1 text-sm">
        {steps.map((st, i) => (
          <li key={i} className="group flex items-center gap-2 rounded px-2 py-1 hover:bg-slate-50">
            <span className="flex h-5 w-5 items-center justify-center rounded-full bg-slate-100 text-[11px] font-semibold text-slate-600">{i + 1}</span>
            <span className="flex-1 truncate text-slate-700">{describeStep(st)}</span>
            <button type="button" title="Remove this step" onClick={() => remove(i)} className="rounded p-0.5 text-slate-400 opacity-0 hover:text-red-600 group-hover:opacity-100"><X className="h-3.5 w-3.5" /></button>
          </li>
        ))}
      </ol>
    </div>
  );
}

export function RefreshButton({ tableId }: { tableId: string }) {
  const web = useStore(s => s.wb.tables.find(t => t.id === tableId)?.web);
  const query = useStore(s => s.wb.queries?.find(q => q.tableId === tableId));
  if (query) {
    return (
      <>
        <Btn size="sm" onClick={() => { void import('../data/queryRuntime').then(m => m.refreshQuery(query.id)); }} title={`Run the query ${query.name} again and replace this table's rows`}><RefreshCw className="h-3.5 w-3.5" />Refresh</Btn>
        <Btn size="sm" onClick={() => useUi.getState().open('queryEditor', { query })} title="Change the source or the applied steps"><ListOrdered className="h-3.5 w-3.5" />Edit query</Btn>
      </>
    );
  }
  return (
    <>
      {web && <Btn size="sm" onClick={() => refreshTableFromWeb(tableId)} title={`Load the latest data from ${web.url}`}><Globe className="h-3.5 w-3.5" />Refresh from web</Btn>}
      <Btn size="sm" onClick={() => refreshTableFromFile(tableId)} title="Load this month's file into the table; saved clean-up steps run again automatically"><RefreshCw className="h-3.5 w-3.5" />Refresh from file</Btn>
    </>
  );
}

// ── Web data: load a table from a link and keep it fresh ─────────────────

function typedWebGrid(grid: string[][]) {
  const sample: string[] = [];
  for (let r = 1; r < Math.min(grid.length, 2000); r++) for (const c of grid[r]) sample.push(c);
  const pref = useStore.getState().wb.settings.dateOrder;
  return typeGrid(grid, detectDateOrder(sample, pref === 'mdy' ? 'mdy' : 'dmy'), 1);
}

const lastWebRefresh: Record<string, number> = {};

/** Reload a web-linked table from its link, replaying its saved clean-up steps. */
export async function refreshTableFromWeb(tableId: string, quiet = false) {
  const s = useStore.getState();
  const t = s.wb.tables.find(x => x.id === tableId);
  if (!t?.web) return false;
  lastWebRefresh[tableId] = Date.now();
  try {
    const { grid } = await fetchWebGrid(t.web.url);
    const { rows } = typedWebGrid(grid);
    const r = useStore.getState().refreshTable(tableId, rows.slice(1), (rows[0] ?? []).map(h => String(h ?? '')));
    if (!quiet || r.missing.length) s.toast(`Refreshed ${t.name} from the web: ${r.rows.toLocaleString()} rows.${r.missing.length ? ` Missing columns: ${r.missing.join(', ')}.` : ''}`, r.missing.length ? 'info' : 'success');
    return true;
  } catch (e) {
    s.toast(`Couldn't refresh ${t.name}: ${(e as Error).message}`, 'error');
    return false;
  }
}

/** Refreshes web-linked tables on their timers while the app is open. */
export function WebAutoRefresh() {
  const linked = useStore(s => s.wb.tables.filter(t => t.web?.every).map(t => `${t.id}:${t.web!.every}`).join('|'));
  useEffect(() => {
    if (!linked) return;
    const tick = () => {
      if (typeof document !== 'undefined' && document.hidden) return;
      for (const t of useStore.getState().wb.tables) {
        const every = t.web?.every;
        if (!every) continue;
        lastWebRefresh[t.id] ??= Date.now();
        if (Date.now() - lastWebRefresh[t.id] >= every * 60_000) void refreshTableFromWeb(t.id, true);
      }
    };
    const h = window.setInterval(tick, 30_000);
    return () => window.clearInterval(h);
  }, [linked]);
  return null;
}

const EVERY = [
  { value: '0', label: 'Only when I click Refresh' }, { value: '5', label: 'Every 5 minutes' }, { value: '15', label: 'Every 15 minutes' },
  { value: '60', label: 'Every hour' }, { value: '1440', label: 'Every day' },
];

export function WebDataDialog({ onClose }: { onClose: () => void }) {
  const [url, setUrl] = useState('');
  const [every, setEvery] = useState('0');
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState('');
  const [preview, setPreview] = useState<{ grid: string[][]; url: string } | null>(null);
  const [name, setName] = useState('');
  const load = async () => {
    if (!url.trim()) return;
    setBusy(true); setErr(''); setPreview(null);
    try { const p = await fetchWebGrid(url); setPreview(p); setName(n => n || nameFromUrl(p.url)); }
    catch (e) { setErr((e as Error).message); }
    finally { setBusy(false); }
  };
  const create = () => {
    if (!preview) return;
    const s = useStore.getState();
    const { rows, colFormats } = typedWebGrid(preview.grid);
    const formats: Record<string, string> = {};
    (rows[0] ?? []).forEach((h, c) => { if (colFormats[c]) formats[String(h).toLowerCase()] = colFormats[c]; });
    const t = s.createTableFromGrid((name.trim() || 'Web data').replace(/[^A-Za-z0-9_ ]/g, '').trim() || 'Web data', rows, formats);
    if (!t) return;
    const web = { url: preview.url, ...(+every ? { every: +every } : {}) };
    s.commit('Link table to web', w => ({ ...w, tables: w.tables.map(x => (x.id === t.id ? { ...x, web } : x)) }));
    lastWebRefresh[t.id] = Date.now();
    s.toast(`Loaded ${(rows.length - 1).toLocaleString()} rows into ${t.name}.${+every ? ` It refreshes ${EVERY.find(e => e.value === every)!.label.toLowerCase()}.` : ' Use Refresh from web in the Data view to update it.'}`, 'success', { label: 'Build a dashboard', run: () => useUi.getState().open('recommend') });
    onClose();
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><Globe className="h-4 w-4 text-sky-600" />Get data from the web</span>} onClose={onClose} width={720}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!preview} onClick={create}>Load {preview ? `${(preview.grid.length - 1).toLocaleString()} rows` : ''}</Btn></>}>
      <form className="flex gap-2" onSubmit={e => { e.preventDefault(); void load(); }}>
        <TextInput autoFocus aria-label="Web address" placeholder="Paste a link to a CSV or JSON file, a Google Sheet or an API" value={url} onChange={e => setUrl(e.target.value)} className="flex-1" />
        <Btn type="submit" disabled={busy || !url.trim()}>{busy ? 'Loading…' : 'Preview'}</Btn>
      </form>
      <p className="mt-2 text-xs text-slate-500">Works with published Google Sheets, GitHub and Dropbox files, open-data portals and JSON APIs. Share links are converted automatically.</p>
      {err && <div className="mt-3 rounded-lg bg-red-50 p-3 text-sm text-red-700">{err}</div>}
      {preview && (
        <div className="mt-4 space-y-3">
          <div className="max-h-56 overflow-auto rounded-lg border border-slate-200">
            <table className="w-full text-xs">
              <thead className="sticky top-0 bg-slate-50"><tr>{preview.grid[0].map((h, i) => <th key={i} className="whitespace-nowrap px-2 py-1 text-left font-semibold text-slate-700">{h}</th>)}</tr></thead>
              <tbody>{preview.grid.slice(1, 8).map((r, i) => <tr key={i} className="border-t border-slate-100">{preview.grid[0].map((_, c) => <td key={c} className="max-w-[180px] truncate whitespace-nowrap px-2 py-1 text-slate-600">{r[c]}</td>)}</tr>)}</tbody>
            </table>
          </div>
          <div className="grid gap-3 sm:grid-cols-2">
            <Field label="Table name"><TextInput value={name} onChange={e => setName(e.target.value)} /></Field>
            <Field label="Keep it up to date"><Select value={every} onChange={setEvery} options={EVERY} /></Field>
          </div>
        </div>
      )}
    </Modal>
  );
}

// ── Data alerts ──────────────────────────────────────────────────────────

const OPS: { value: DataAlert['op']; label: string }[] = [
  { value: 'gt', label: 'goes above' }, { value: 'lt', label: 'drops below' }, { value: 'gte', label: 'is at least' }, { value: 'lte', label: 'is at most' },
  { value: 'changeUp', label: 'rises by more than % (vs last evaluation)' }, { value: 'changeDown', label: 'falls by more than % (vs last evaluation)' },
];

function alertFields(): { value: string; label: string; ref: FieldRef }[] {
  const s = useStore.getState();
  const out = s.wb.measures.map(m => ({ value: 'm:' + m.id, label: m.name, ref: { measure: m.id } as FieldRef }));
  for (const t of s.wb.tables) {
    const ds = s.model.dataset(t.id);
    ds?.headers.forEach((h, i) => { if (ds.types[i] === 'number') out.push({ value: `c:${t.id}:${h}`, label: `Total ${t.name}[${h}]`, ref: { table: t.id, column: h, agg: 'sum' } }); });
  }
  return out;
}

function evaluate(a: DataAlert, current: number | null, previous: number | undefined): boolean {
  if (current === null) return false;
  switch (a.op) {
    case 'gt': return current > a.value;
    case 'lt': return current < a.value;
    case 'gte': return current >= a.value;
    case 'lte': return current <= a.value;
    case 'changeUp': return previous !== undefined && previous !== 0 && (current - previous) / Math.abs(previous) * 100 > a.value;
    case 'changeDown': return previous !== undefined && previous !== 0 && (previous - current) / Math.abs(previous) * 100 > a.value;
  }
}

export function useAlertStatus(): { alert: DataAlert; value: number | null; triggered: boolean }[] {
  const alerts = useStore(s => s.wb.alerts);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  return useMemo(() => (alerts ?? []).filter(a => a.enabled).map(a => {
    const v = model.fieldValue(a.field, []);
    const value = typeof v === 'number' ? v : null;
    return { alert: a, value, triggered: evaluate(a, value, lastValues.get(a.id)) };
  }), [alerts, model, gen]);
}

const NO_ALERTS: DataAlert[] = [];
const lastValues = new Map<string, number>();
const wasTriggered = new Set<string>();

/** Mounted once: notifies when an alert starts to trigger (after data edits, refreshes, imports). */
export function AlertWatcher() {
  const status = useAlertStatus();
  const first = useRef(true);
  useEffect(() => {
    for (const { alert, value, triggered } of status) {
      if (triggered && !wasTriggered.has(alert.id) && !first.current) useStore.getState().toast(`🔔 ${alert.name}`, 'info', { label: 'View alerts', run: () => useUi.getState().open('alerts') });
      if (triggered) wasTriggered.add(alert.id); else wasTriggered.delete(alert.id);
      if (value !== null) lastValues.set(alert.id, value);
    }
    first.current = false;
  }, [status]);
  return null;
}

export function AlertBell() {
  const status = useAlertStatus();
  const on = status.filter(s => s.triggered).length;
  if (!status.length) return null;
  return (
    <button type="button" onClick={() => useUi.getState().open('alerts')} title={on ? `${on} alert${on > 1 ? 's' : ''} triggered` : 'Data alerts'}
      className={cx('relative rounded-md p-1.5 transition-colors', on ? 'text-amber-600 hover:bg-amber-50' : 'text-slate-500 hover:bg-slate-100')}>
      {on ? <BellRing className="h-4 w-4 animate-pulse" /> : <Bell className="h-4 w-4" />}
      {on > 0 && <span className="absolute -right-0.5 -top-0.5 min-w-4 rounded-full bg-amber-500 px-1 text-[10px] font-semibold leading-4 text-white">{on}</span>}
    </button>
  );
}

export function AlertsDialog({ onClose }: { onClose: () => void }) {
  const alerts = useStore(s => s.wb.alerts) ?? NO_ALERTS;
  const status = useAlertStatus();
  const fields = useMemo(alertFields, []);
  const [field, setField] = useState(fields[0]?.value ?? '');
  const [op, setOp] = useState<DataAlert['op']>('lt');
  const [value, setValue] = useState('');
  const model = useStore(s => s.model);
  const add = () => {
    const f = fields.find(x => x.value === field);
    const n = Number(value);
    if (!f || value.trim() === '' || isNaN(n)) { useStore.getState().toast('Choose a number and a threshold.', 'error'); return; }
    const label = `${f.label} ${OPS.find(o => o.value === op)!.label.replace(' (vs last evaluation)', '').replace('%', '')} ${op.startsWith('change') ? n + '%' : formatValue(n, model.fieldFormat(f.ref) ?? '#,##0.##').text}`;
    useStore.getState().setAlerts([...alerts, { id: newId('al'), name: label, field: f.ref, op, value: n, enabled: true }]);
    setValue('');
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><Bell className="h-4 w-4 text-amber-500" />Data alerts</span>} onClose={onClose} width={640}>
      <p className="mb-3 text-sm text-slate-600">Get notified the moment a number crosses a line: after you edit data, refresh a table or import a file. The bell in the top bar shows how many are triggered.</p>
      <div className="mb-4 grid gap-2 rounded-lg bg-slate-50 p-3 sm:grid-cols-[1fr_1fr_120px_auto]">
        <Select value={field} onChange={setField} options={fields.map(f => ({ value: f.value, label: f.label }))} placeholder="Number…" />
        <Select value={op} onChange={v => setOp(v as DataAlert['op'])} options={OPS} />
        <TextInput value={value} onChange={e => setValue(e.target.value)} placeholder={op.startsWith('change') ? '% e.g. 10' : 'Threshold'} inputMode="decimal" onKeyDown={e => { if (e.key === 'Enter') add(); }} />
        <Btn variant="primary" onClick={add}><Plus className="h-4 w-4" />Add</Btn>
      </div>
      {!alerts.length ? <EmptyState icon={<Bell className="h-6 w-6" />} title="No alerts yet">For example: "Total Revenue drops below 1,000,000".</EmptyState> : (
        <ul className="space-y-2">
          {alerts.map(a => {
            const st = status.find(x => x.alert.id === a.id);
            return (
              <li key={a.id} className={cx('flex items-center gap-3 rounded-lg border p-3', st?.triggered ? 'border-amber-300 bg-amber-50' : 'border-slate-200 bg-white')}>
                {st?.triggered ? <BellRing className="h-4 w-4 text-amber-600" /> : <Bell className="h-4 w-4 text-slate-400" />}
                <div className="min-w-0 flex-1">
                  <div className="font-medium text-slate-900">{a.name}</div>
                  <div className="text-xs text-slate-500">{!a.enabled ? 'Paused' : st?.triggered ? 'Triggered now' : 'Watching'}{st?.value !== null && st?.value !== undefined ? ` · current value ${formatValue(st.value, model.fieldFormat(a.field) ?? '#,##0.##').text}` : ''}</div>
                </div>
                <label className="flex items-center gap-1 text-xs text-slate-600"><input type="checkbox" className="accent-blue-600" checked={a.enabled} onChange={e => useStore.getState().setAlerts(alerts.map(x => (x.id === a.id ? { ...x, enabled: e.target.checked } : x)))} />On</label>
                <button type="button" title="Delete alert" onClick={() => useStore.getState().setAlerts(alerts.filter(x => x.id !== a.id))} className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600"><Trash2 className="h-4 w-4" /></button>
              </li>
            );
          })}
        </ul>
      )}
    </Modal>
  );
}

// ── Autopilot ────────────────────────────────────────────────────────────

/** One click: clean the data, individually analyze each sheet into 2 reports + 1 consolidated analytics report, keeping datasheets intact. */
export interface AutopilotOptions {
  /** the sheets to use (all sheets with data when left out) */
  sheetIds?: string[];
  /** answers to the questions Autopilot asks; without them, a question opens the pop-up first */
  answers?: PilotAnswers;
}

let pilotRunning = false;

/**
 * Autopilot: reads the workbook first (which sheets are data, lookups, a calendar, copies), asks
 * when something is unclear, then cleans the chosen sheets and builds a short set of pages: two
 * for the main table, shared pages for the tables linked to it, one consolidated page. Every
 * step runs a sheet or a page at a time between frames, so the page answers clicks throughout,
 * however many sheets the workbook has.
 */
export async function autopilot(opts: AutopilotOptions = {}) {
  if (pilotRunning) { useStore.getState().toast('Autopilot is already building. It will open the dashboards when it is done.', 'info'); return; }
  const s = useStore.getState();
  s.toasts.forEach(t => s.dismissToast(t.id));
  const pick = opts.sheetIds ? new Set(opts.sheetIds) : null;

  // 1. Ensure every chosen sheet with data has a table definition in wb.tables (without adding random sheets)
  let curWb = s.wb;
  let createdAny = false;
  for (const sh of curWb.sheets) {
    if (sh.hidden || (pick && !pick.has(sh.id))) continue;
    const hasTable = curWb.tables.some(t => t.sheetId === sh.id);
    if (!hasTable) {
      const detected = detectTables(sh);
      if (detected.length > 0) {
        const d = detected[0];
        const res = createTable(curWb, sh.id, d.range, d.title || sh.name);
        curWb = res.wb;
        createdAny = true;
      } else {
        const ext = usedExtent(sh);
        if (ext.rows >= 1 && ext.cols >= 1) {
          let hasVal = false;
          for (let r = 0; r < Math.min(ext.rows, 50); r++) {
            if ((sh.rows[r] ?? []).some(v => v !== null && v !== undefined && v !== '')) { hasVal = true; break; }
          }
          if (hasVal) {
            const res = createTable(curWb, sh.id, { r1: 0, c1: 0, r2: Math.max(0, ext.rows - 1), c2: Math.max(0, ext.cols - 1) }, sh.name);
            curWb = res.wb;
            createdAny = true;
          }
        }
      }
    }
  }
  if (createdAny) {
    useStore.getState().commit('Autopilot: recognize data tables', () => curWb);
  }

  const latestWb = useStore.getState().wb;
  const chosenTables = latestWb.tables.filter(t => !pick || pick.has(t.sheetId));
  if (!chosenTables.length) {
    useStore.getState().toast(pick ? 'None of the chosen sheets has data. Pick other sheets with the arrow beside the button.' : 'Autopilot needs a data sheet. Add or import data first.', 'info');
    return;
  }

  const ui = useUi.getState();
  pilotRunning = true;
  autopilotAt = performance.now();
  // yield to the browser often: whenever ~40 ms of work has run, paint and handle clicks first
  let sliceAt = performance.now();
  const step = async (done: number, stage: string) => { ui.setLoading({ done, stage }); await nextFrame(); sliceAt = performance.now(); };
  const maybeYield = async (done: number, stage: string) => { if (performance.now() - sliceAt > 40) await step(done, stage); };
  const rows = chosenTables.reduce((n, t) => n + (t.big?.rows ?? Math.max(0, t.endRow - t.headerRow)), 0);
  ui.setLoading({
    title: 'Autopilot',
    done: 0.02,
    stage: `Reading ${chosenTables.length} sheet${chosenTables.length > 1 ? 's' : ''} (${rows.toLocaleString()} rows)`,
    note: 'Working out which sheets are data, lookups and calendars, then cleaning and building a short set of dashboards. Your data sheets stay as they are.',
  });

  try {
    await nextFrame();
    const [{ readWorkbook, planPilotPages, buildPilotPage }, { applyPlansGently }, { profileTable }] = await Promise.all([
      import('../../engine/autopilotPlan'),
      import('../report/Recommend'),
      import('../../engine/understand'),
    ]);

    // 2. Read each chosen sheet, one at a time (profiles are kept per sheet, so this is the slow part done once)
    for (let i = 0; i < chosenTables.length; i++) {
      const t = useStore.getState().wb.tables.find(x => x.id === chosenTables[i].id);
      if (t) profileTable(useStore.getState().model, t);
      await maybeYield(0.02 + 0.08 * (i / chosenTables.length), `Reading "${t?.name ?? ''}"`);
    }
    const sheetIds = opts.sheetIds ?? chosenTables.map(t => t.sheetId);
    let reading = readWorkbook(useStore.getState().wb, useStore.getState().model, sheetIds);
    // something only the person can settle: ask first, build after the answer
    if ((reading.questions.length || planPilotPages(reading).leftOut.length) && !opts.answers) {
      ui.setLoading(null);
      pilotRunning = false;
      useUi.getState().open('autopilot', { sheetIds });
      return;
    }

    // 3. Clean data problems with Data Doctor on the chosen data tables (lookups too: their keys must match)
    await step(0.12, 'Checking data quality');
    const usedIds = new Set(reading.sheets.filter(r => r.role !== 'copy' || opts.answers?.copies === 'each').map(r => r.tableId));
    const todo = fixOrder(diagnose(useStore.getState().wb, useStore.getState().model)).filter(
      i => usedIds.has(i.tableId) && (i.severity !== 'low' || i.kind === 'blankRows' || i.kind === 'spaces'),
    );
    let fixes = 0;
    for (const i of todo) {
      await step(0.12 + 0.2 * (fixes / Math.max(1, todo.length)), `Fixing: ${i.fixLabel.toLowerCase()}`);
      useStore.getState().applyStep(i.tableId, i.fix);
      fixes++;
    }

    // 4. Auto-format each used data sheet in place, a sheet at a time
    const used = useStore.getState().wb.sheets.filter(sh => !sh.protected && reading.sheets.some(r => r.sheetId === sh.id && usedIds.has(r.tableId)));
    for (let i = 0; i < used.length; i++) {
      await maybeYield(0.34 + 0.08 * (i / used.length), `Formatting "${used[i].name}"`);
      useStore.getState().autoFormat(used[i].id);
    }

    // Big tables profiling if applicable
    if (useStore.getState().wb.tables.some(t => t.big && usedIds.has(t.id))) {
      await step(0.43, 'Totalling the big tables');
      await (await import('../../io/bigStats')).loadAllBigTotals(useStore.getState().model);
    }
    // cleaning and formatting changed the sheets: read them again one at a time (so the planning
    // below finds every sheet already read and does not redo them all in one long block)
    {
      // every table, not only the chosen ones: the dashboards look across relationships to all of them
      const all = useStore.getState().wb.tables.map(t => t.id);
      for (let i = 0; i < all.length; i++) {
        const t = useStore.getState().wb.tables.find(x => x.id === all[i]);
        if (t) profileTable(useStore.getState().model, t);
        await maybeYield(0.44, `Reading "${t?.name ?? ''}" again after cleaning`);
      }
      reading = readWorkbook(useStore.getState().wb, useStore.getState().model, sheetIds);
    }

    // 5. Plan the pages from what each sheet is, then work out each page between frames
    const { pages: planned, leftOut } = planPilotPages(reading, opts.answers);
    const plansToApply: DashboardPlan[] = [];
    for (let i = 0; i < planned.length; i++) {
      await step(0.46 + 0.24 * (i / planned.length), `Planning "${planned[i].title}"`);
      const st = useStore.getState();
      try {
        const p = buildPilotPage(st.wb, st.model, planned[i]);
        if (p && p.visuals.length) plansToApply.push(p);
      } catch (e) { console.warn('Autopilot could not plan', planned[i].title, e); }
    }

    // 6. Add every page in one step (one undo, one redraw), checking the charts between frames
    const madePages = await applyPlansGently(plansToApply, (d, label) => step(0.7 + 0.2 * d, label));

    // 7. Pivot tables for the data sheets used
    await step(0.92, 'Creating analytical pivot tables');
    let addedPivots = 0;
    try {
      const { recommendPivots } = await import('../../engine/autopivot');
      const st = useStore.getState();
      const have = new Set(st.wb.pivots.map(p => p.name.toLowerCase()));
      const facts = new Set(reading.sheets.filter(r => r.role === 'fact').map(r => r.tableId));
      const pivotDefs = recommendPivots(st.wb, st.model).map(p => p.def).filter(d => !have.has(d.name.toLowerCase()) && (!d.tableId || facts.has(d.tableId)));
      if (pivotDefs.length > 0) {
        useStore.getState().commit('Auto pivots (Autopilot)', w => ({ ...w, pivots: [...w.pivots, ...pivotDefs] }));
        addedPivots = pivotDefs.length;
      }
    } catch (e) {
      console.warn('Auto pivots failed in autopilot:', e);
    }

    // 8. Open the report on the main table's overview
    await step(0.97, 'Opening dashboards');
    const currentWb = useStore.getState().wb;
    const rep = currentWb.reports.find(r => r.id === useStore.getState().activeReportId) ?? currentWb.reports[0];
    const made = new Set(madePages.map(m => m.id));
    const fresh = rep?.pages.filter(p => made.has(p.id)) ?? [];
    const targetPage = fresh[0] ?? rep?.pages[0];
    useStore.setState({
      view: 'report',
      activeReportId: rep?.id,
      activePageId: targetPage?.id,
      selectedVisualId: undefined,
      crossFilter: undefined,
    });

    ui.setLoading(null);
    const count = (r: string) => reading.sheets.filter(x => x.role === r).length;
    const skipped = [count('lookup') && `${count('lookup')} lookup${count('lookup') > 1 ? 's' : ''}`, count('calendar') && 'the calendar', count('copy') && opts.answers?.copies !== 'each' && `${count('copy')} cop${count('copy') > 1 ? 'ies' : 'y'}`].filter(Boolean);
    const pivotMsg = addedPivots ? ` and ${addedPivots} pivot table${addedPivots > 1 ? 's' : ''}` : '';
    useStore.getState().toast(
      `Autopilot complete: ${reading.sheets.length} sheet${reading.sheets.length > 1 ? 's' : ''} read into ${madePages.length} page${madePages.length === 1 ? '' : 's'}${skipped.length ? ` (${skipped.join(', ')} folded into the data pages)` : ''}${fixes ? `, fixed ${fixes} data issue${fixes > 1 ? 's' : ''}` : ''}${pivotMsg}.${leftOut.length ? ` No room for ${leftOut.length} more sheet${leftOut.length > 1 ? 's' : ''} (${leftOut.slice(0, 3).join(', ')}${leftOut.length > 3 ? '…' : ''}): pick them with the arrow beside the button.` : ' Data sheets kept intact.'}`,
      'success',
      { label: 'Show insights', run: () => useUi.getState().open('insights') },
    );
  } finally {
    pilotRunning = false;
    if (useUi.getState().loading) ui.setLoading(null);
  }
}
