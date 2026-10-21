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
export function checkDataQuietly() {
  if (performance.now() - autopilotAt < 8000) return;   // Autopilot already handled it
  const s = useStore.getState();
  const issues = diagnose(s.wb, s.model).filter(i => i.severity !== 'low');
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

/** One click: clean the data, build the best dashboards, then show what's interesting. */
export async function autopilot() {
  const s = useStore.getState();
  s.toasts.forEach(t => s.dismissToast(t.id));
  if (!s.wb.tables.length) { s.toast('Autopilot needs a table. Open or import a data file first.', 'info'); return; }
  autopilotAt = performance.now();
  // every step gets its own moment on screen, so the page keeps answering and shows how far along it is
  const ui = useUi.getState();
  // a big table counts every row, not the preview in its sheet
  const rows = s.wb.tables.reduce((n, t) => n + (t.big?.rows ?? Math.max(0, t.endRow - t.headerRow)), 0);
  const step = async (done: number, stage: string) => { ui.setLoading({ done, stage }); await nextFrame(); };
  ui.setLoading({ title: 'Autopilot', done: 0.02, stage: `Checking ${rows.toLocaleString()} rows for problems`, note: 'Cleaning the data and building dashboards, one step at a time. Each chart then fills in on its own as its numbers are ready.' });
  try {
    await nextFrame();
    const [{ recommendDashboards }, { applyPlan }, auto] = await Promise.all([import('../../engine/recommend'), import('../report/Recommend'), import('../../engine/autoSheet')]);
    // report-style sheets (bands of months, plan and actual, sections, totals) are first laid out as plain tables
    await step(0.06, 'Reading the report sheets');
    const before = useStore.getState();
    const tidied = auto.tidyWorkbook(before.wb, (sid, r, c) => before.engine.getValue(sid, r, c));
    if (tidied.tableIds.length) useStore.getState().commit('Autopilot: lay out report figures', () => tidied.wb);
    const todo = fixOrder(diagnose(useStore.getState().wb, useStore.getState().model)).filter(i => i.severity !== 'low' || i.kind === 'blankRows' || i.kind === 'spaces');
    let fixes = 0;
    for (const i of todo) {
      await step(0.1 + 0.3 * (fixes / Math.max(1, todo.length)), `Fixing: ${i.fixLabel.toLowerCase()}`);
      useStore.getState().applyStep(i.tableId, i.fix);
      fixes++;
    }
    await step(0.45, 'Choosing the dashboards that suit this data');
    // big tables are profiled from the totals of all their rows
    if (useStore.getState().wb.tables.some(t => t.big)) await (await import('../../io/bigStats')).loadAllBigTotals(useStore.getState().model);
    // the three best, and the map view whenever the data has places (it is never left out)
    // report figures get dashboards built for them (plan against actual, by month, by line); plain data the usual ones
    const biggest = tidied.tableIds.map((id, i) => ({ id, t: tidied.tidy[i] })).sort((a, b) => b.t.rows.length - a.t.rows.length).slice(0, 3);
    const figurePlans = biggest.map(x => auto.figuresPlan(x.id, x.t, x.t.name || 'Figures')).filter((p): p is NonNullable<typeof p> => !!p && p.visuals.length > 0);
    const all = figurePlans.length ? [] : recommendDashboards(useStore.getState().wb, useStore.getState().model);
    const plans = figurePlans.length ? figurePlans : [...all.slice(0, 3), ...all.slice(3).filter(p => p.id === 'where')];
    for (let i = 0; i < plans.length; i++) {
      await step(0.55 + 0.32 * (i / Math.max(1, plans.length)), `Building "${plans[i].title}"`);
      applyPlan(plans[i], { navigate: i === 0 });
    }
    await step(0.90, 'Creating analytical pivot tables');
    let addedPivots = 0;
    try {
      const { recommendPivots } = await import('../../engine/autopivot');
      const st = useStore.getState();
      const have = new Set(st.wb.pivots.map(p => p.name.toLowerCase()));
      const pivotDefs = (biggest.length ? biggest.flatMap(x => auto.figuresPivots(x.id, x.t, x.t.name || 'Figures')) : recommendPivots(st.wb, st.model).map(p => p.def)).filter(d => !have.has(d.name.toLowerCase()));
      if (pivotDefs.length > 0) {
        useStore.getState().commit('Auto pivots (Autopilot)', w => ({ ...w, pivots: [...w.pivots, ...pivotDefs] }));
        addedPivots = pivotDefs.length;
      }
    } catch (e) {
      console.warn('Auto pivots failed in autopilot:', e);
    }
    await step(0.96, 'Drawing the first page');
    ui.setLoading(null);
    const pivotMsg = addedPivots ? ` and ${addedPivots} pivot table${addedPivots > 1 ? 's' : ''}` : '';
    const readNote = tidied.sheets ? `read ${tidied.sheets} report sheet${tidied.sheets > 1 ? 's' : ''} into plain tables (sheet "Model data"${tidied.questions.length ? `; ${tidied.questions.length} assumption${tidied.questions.length > 1 ? 's' : ''} to check with Auto sheet` : ''}), ` : '';
    useStore.getState().toast(`Autopilot: ${readNote}${fixes ? `fixed ${fixes} data problem${fixes > 1 ? 's' : ''}, ` : ''}built ${plans.length} dashboard${plans.length === 1 ? '' : 's'}${pivotMsg}. Here is what stands out.`, 'success');
    // the insights open once the page's visuals are drawn, so the two do not compete
    const { whenIdle } = await import('../report/schedule');
    await whenIdle();
    setTimeout(() => useUi.getState().open('insights'), 300);
  } finally {
    if (useUi.getState().loading) ui.setLoading(null);
  }
}
