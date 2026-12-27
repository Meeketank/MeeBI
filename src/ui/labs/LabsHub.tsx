// MeeLabs: one place for the free add-ins (MeeQuant Lab, MeeStats Pack, MeeKit) and the
// MeeVisuals report visuals. Each add-in shows its inputs with a worked example filled in, works
// the answer out as you type, explains it in words, and can send every table to a sheet.

import { useMemo, useState, type ReactNode } from 'react';
import { BarChart3, Boxes, Calculator, Download, FlaskConical, Gauge, RotateCcw, Search, Sheet as SheetIcon, Sigma, Wrench, Eraser, Puzzle } from 'lucide-react';
import { Chart as ChartJS, CategoryScale, LinearScale, PointElement, LineElement, BarElement, Tooltip, Legend } from 'chart.js';
import { Line, Bar } from 'react-chartjs-2';
import { Btn, Modal, Select, TextArea, TextInput, cx } from '../common';
import { useStore } from '../../store/store';
import { LAB_GROUPS, LAB_MODULES, findLab, runLab, searchLabs } from '../../engine/labs';
import type { VisualType } from '../../engine/types';
import type { GridSpec, GridValue, InputSpec, LabChart, LabModule, LabResult, LabValues } from '../../engine/labs/types';
import { GridEditor } from './GridEditor';
import { download, sendSheets } from '../tools/output';
import { MEE_VISUALS } from '../report/meeVisualInfo';
import { ADD_VISUAL_EVENT, VISUAL_ICON, type AddVisualDetail } from '../report/visualGallery';

ChartJS.register(CategoryScale, LinearScale, PointElement, LineElement, BarElement, Tooltip, Legend);

const LAST_KEY = 'meebi.labs.last';
const GROUP_ICON: Record<string, ReactNode> = { quant: <Calculator className="h-4 w-4" />, stats: <Sigma className="h-4 w-4" />, kit: <Wrench className="h-4 w-4" />, plugin: <Puzzle className="h-4 w-4" /> };
const COLORS = ['#2563eb', '#f59e0b', '#10b981', '#8b5cf6', '#ef4444', '#0ea5e9', '#64748b'];

function readLast(): string | null { try { return localStorage.getItem(LAST_KEY); } catch { return null; } }
function saveLast(id: string) { try { localStorage.setItem(LAST_KEY, id); } catch { /* private window */ } }

export function LabsHub({ initial, onClose }: { initial?: string; onClose: () => void }) {
  const [cur, setCur] = useState<string>(() => (initial && (initial === 'visuals' || findLab(initial)) ? initial : readLast() && (readLast() === 'visuals' || findLab(readLast()!)) ? readLast()! : 'optima'));
  const [q, setQ] = useState('');
  const [values, setValues] = useState<Record<string, LabValues>>({});
  const pick = (id: string) => { setCur(id); saveLast(id); };
  const hits = useMemo(() => new Set(searchLabs(q).map(m => m.id)), [q]);
  const visualHits = MEE_VISUALS.filter(v => !q.trim() || `${v.name} ${v.classic} ${v.words}`.toLowerCase().includes(q.trim().toLowerCase()));
  const mod = findLab(cur);
  const title = mod ? `${mod.name}` : 'MeeVisuals';
  return (
    <Modal width={1240} onClose={onClose} title={<span className="flex items-center gap-2"><FlaskConical className="h-4 w-4 text-violet-600" />MeeLabs <span className="text-xs font-normal text-slate-500">· free add-ins · {title}</span></span>}>
      <div className="flex min-h-[32rem] flex-col gap-3 md:flex-row">
        <nav aria-label="MeeLabs add-ins" className="flex shrink-0 flex-col gap-2 md:w-60">
          <label className="relative block">
            <Search className="pointer-events-none absolute left-2 top-2 h-4 w-4 text-slate-400" />
            <TextInput type="search" value={q} onChange={e => setQ(e.target.value)} placeholder="Search add-ins (queue, t-test, QR…)" aria-label="Search add-ins" className="pl-7" />
          </label>
          <div className="flex gap-1 overflow-x-auto md:max-h-[66vh] md:flex-col md:overflow-y-auto md:overflow-x-visible md:pr-1">
            {LAB_GROUPS.map(gr => {
              const mods = LAB_MODULES.filter(m => m.group === gr.id && hits.has(m.id));
              if (!mods.length) return null;
              return (
                <div key={gr.id} className="flex shrink-0 gap-1 md:flex-col">
                  <div className="hidden items-center gap-1.5 px-2 pt-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500 md:flex" title={gr.text}>{GROUP_ICON[gr.id]}{gr.name}</div>
                  {mods.map(m => <NavItem key={m.id} active={cur === m.id} onClick={() => pick(m.id)} label={m.name} sub={m.classic} />)}
                </div>
              );
            })}
            {visualHits.length > 0 && (
              <div className="flex shrink-0 gap-1 md:flex-col">
                <div className="hidden items-center gap-1.5 px-2 pt-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500 md:flex"><Gauge className="h-4 w-4" />MeeVisuals</div>
                <NavItem active={cur === 'visuals'} onClick={() => pick('visuals')} label="Report visuals" sub={`${MEE_VISUALS.length} visuals: speedometer, word cloud…`} />
              </div>
            )}
            {!hits.size && !visualHits.length && <p className="px-2 py-3 text-xs text-slate-500">No add-in matches "{q}".</p>}
          </div>
        </nav>
        <div className="min-w-0 flex-1 md:max-h-[74vh] md:overflow-y-auto md:pr-1">
          {mod ? <LabPanel key={mod.id} mod={mod} values={values[mod.id] ?? null} setValues={v => setValues(s => ({ ...s, [mod.id]: v }))} onClose={onClose} /> : <VisualsPanel q={q} onClose={onClose} />}
        </div>
      </div>
    </Modal>
  );
}

function NavItem({ active, onClick, label, sub }: { active: boolean; onClick: () => void; label: string; sub: string }) {
  return (
    <button type="button" onClick={onClick} aria-current={active ? 'page' : undefined} title={sub}
      className={cx('flex shrink-0 flex-col rounded-lg px-3 py-1.5 text-left', active ? 'bg-violet-600 text-white shadow-sm' : 'text-slate-700 hover:bg-slate-100')}>
      <span className="whitespace-nowrap text-sm font-medium">{label}</span>
      <span className={cx('hidden truncate text-[11px] md:block', active ? 'text-violet-100' : 'text-slate-500')}>{sub}</span>
    </button>
  );
}

function blankFor(spec: GridSpec, ex: GridValue): GridValue {
  const blank = (n: number) => Array.from({ length: n }, () => '');
  return { cols: ex.cols, rows: ex.rows.map(r => ({ label: spec.rowLabel ? r.label : '', cells: blank(r.cells.length) })), ...(ex.top ? { top: blank(ex.top.length) } : {}), ...(ex.bottom ? { bottom: blank(ex.bottom.length) } : {}) };
}

function LabPanel({ mod, values, setValues: keep, onClose }: { mod: LabModule; values: LabValues | null; setValues: (v: LabValues) => void; onClose: () => void }) {
  const [v, setV] = useState<LabValues>(() => values ?? mod.example());
  const setValues = (x: LabValues) => { setV(x); keep(x); };
  const out = useMemo(() => runLab(mod, v), [mod, v]);
  const set = (k: string, x: LabValues[string]) => setValues({ ...v, [k]: x });
  const clear = () => {
    const ex = mod.example();
    const next: LabValues = {};
    for (const spec of mod.inputs) {
      if (spec.kind === 'grid') next[spec.key] = blankFor(spec, ex[spec.key] as GridValue);
      else next[spec.key] = spec.kind === 'select' ? (ex[spec.key] as string) : '';
    }
    setValues(next);
  };
  const shown = mod.inputs.filter(s => !s.showIf || s.showIf(v));
  const params = shown.filter(s => s.kind !== 'grid' && s.kind !== 'textarea');
  const blocks = shown.filter(s => s.kind === 'grid' || s.kind === 'textarea');
  return (
    <div className="space-y-3">
      <div className="flex flex-wrap items-start justify-between gap-2">
        <div>
          <h3 className="text-base font-semibold text-slate-900">{mod.name} <span className="ml-1 rounded bg-violet-50 px-1.5 py-0.5 align-middle text-[11px] font-medium text-violet-700">{mod.classic}</span></h3>
          <p className="text-xs text-slate-500">{mod.blurb}</p>
        </div>
        <div className="flex gap-1.5">
          <Btn size="sm" onClick={() => setValues(mod.example())} title="Put the worked example back"><RotateCcw className="h-3.5 w-3.5" />Example</Btn>
          <Btn size="sm" onClick={clear} title="Empty every box to start your own"><Eraser className="h-3.5 w-3.5" />Clear</Btn>
        </div>
      </div>
      {params.length > 0 && <div className="grid gap-2 sm:grid-cols-2 lg:grid-cols-3">{params.map(s => <ParamInput key={s.key} spec={s} value={(v[s.key] as string) ?? ''} onChange={x => set(s.key, x)} />)}</div>}
      {blocks.map(s => (
        <div key={s.key}>
          <div className="mb-1 flex items-baseline justify-between gap-2"><span className="text-xs font-semibold text-slate-700">{s.label}</span>{s.hint && <span className="text-[11px] text-slate-500">{s.hint}</span>}</div>
          {s.kind === 'grid' ? <GridEditor spec={s} value={(v[s.key] as GridValue) ?? (mod.example()[s.key] as GridValue)} onChange={g => set(s.key, g)} />
            : <TextArea rows={s.kind === 'textarea' ? s.rows ?? 4 : 4} value={(v[s.key] as string) ?? ''} onChange={e => set(s.key, e.target.value)} placeholder={s.kind === 'textarea' ? s.placeholder : undefined} aria-label={s.label} />}
        </div>
      ))}
      <ResultView mod={mod} out={out} onClose={onClose} />
    </div>
  );
}

function ParamInput({ spec, value, onChange }: { spec: InputSpec; value: string; onChange: (v: string) => void }) {
  return (
    <label className="block text-xs">
      <span className="mb-0.5 block font-medium text-slate-700" title={spec.hint}>{spec.label}</span>
      {spec.kind === 'select' ? <Select value={value} onChange={onChange} options={spec.options} aria-label={spec.label} className="w-full" />
        : <TextInput inputMode={spec.kind === 'number' ? 'decimal' : undefined} value={value} onChange={e => onChange(e.target.value)} aria-label={spec.label} placeholder={spec.kind === 'number' || spec.kind === 'text' ? spec.placeholder : undefined} />}
      {spec.hint && spec.kind !== 'select' && <span className="mt-0.5 block text-[11px] text-slate-500">{spec.hint}</span>}
    </label>
  );
}

function ResultView({ mod, out, onClose }: { mod: LabModule; out: { result?: LabResult; error?: string }; onClose: () => void }) {
  const toast = (m: string, k: 'success' | 'info' | 'error' = 'success') => useStore.getState().toast(m, k);
  if (out.error) return <div role="alert" className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-sm text-amber-900">{out.error}</div>;
  const r = out.result!;
  const send = () => {
    const sets = r.tables.filter(t => t.rows.length).map(t => ({ ds: { name: `${mod.name} ${t.title}`.slice(0, 31), headers: t.headers.map((h, i) => h || (i ? `Column ${i + 1}` : 'Item')), rows: t.rows.map(row => row.map(c => (c === null ? null : c))) }, preamble: [`${mod.name}: ${t.title}`, r.headline], table: true }));
    if (!sets.length) { toast('There is no table to send.', 'info'); return; }
    toast(sendSheets(sets, mod.name));
    onClose();
  };
  const savePng = (svg: string, name: string) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      c.width = img.width; c.height = img.height;
      c.getContext('2d')!.drawImage(img, 0, 0);
      c.toBlob(b => { if (b) download(name.replace(/\.svg$/, '.png'), b, 'image/png'); });
    };
    img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
  };
  return (
    <section aria-label="Result" className="space-y-3 rounded-xl border border-violet-200 bg-violet-50/40 p-3">
      <div aria-live="polite">
        <div className="text-[11px] font-semibold uppercase tracking-wide text-violet-700">Answer</div>
        <p className="text-sm font-semibold text-slate-900">{r.headline}</p>
        {r.notes.length > 0 && <ul className="mt-1 list-disc space-y-0.5 pl-5 text-xs text-slate-700">{r.notes.map((n, i) => <li key={i}>{n}</li>)}</ul>}
      </div>
      {r.svg && <div className="flex justify-center rounded-lg border border-slate-200 bg-white p-3">{/* an <img> never runs scripts, so SVG built from workbook text cannot inject markup */}<img className="h-auto max-w-full" alt={`${mod.name} picture`} src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(r.svg)}`} /></div>}
      {r.chart && <LabChartView chart={r.chart} />}
      {r.tables.map((t, i) => <ResultTable key={i} t={t} />)}
      <div className="flex flex-wrap gap-1.5">
        {r.tables.some(t => t.rows.length) && <Btn size="sm" variant="primary" onClick={send}><SheetIcon className="h-3.5 w-3.5" />Send to a sheet</Btn>}
        {r.file && <Btn size="sm" onClick={() => download(r.file!.name, r.file!.content, r.file!.mime)}><Download className="h-3.5 w-3.5" />Save {r.file.name.endsWith('.html') ? 'letters (printable page)' : 'SVG'}</Btn>}
        {r.svg && <Btn size="sm" onClick={() => savePng(r.svg!, r.file?.name ?? 'picture.svg')}><Download className="h-3.5 w-3.5" />Save PNG</Btn>}
      </div>
    </section>
  );
}

function ResultTable({ t }: { t: LabResult['tables'][number] }) {
  const MAX = 200;
  const fmt = (c: unknown) => (c === null || c === undefined || c === '' ? '' : typeof c === 'number' ? c.toLocaleString('en-US', { maximumFractionDigits: 6 }) : String(c));
  return (
    <div>
      <div className="mb-1 text-xs font-semibold text-slate-700">{t.title}</div>
      <div className="max-h-72 overflow-auto rounded-lg border border-slate-200 bg-white">
        <table className="w-full border-collapse text-left text-xs">
          <thead><tr className="sticky top-0 bg-slate-100 text-slate-700">{t.headers.map((h, i) => <th key={i} scope="col" className="whitespace-nowrap border-l border-slate-200 px-2 py-1 font-semibold first:border-l-0">{h}</th>)}</tr></thead>
          <tbody>
            {t.rows.slice(0, MAX).map((row, ri) => (
              <tr key={ri} className={ri % 2 ? 'bg-slate-50/70' : ''}>
                {t.headers.map((_, ci) => <td key={ci} className={cx('border-l border-slate-100 px-2 py-1 first:border-l-0', typeof row[ci] === 'number' ? 'text-right tabular-nums' : 'whitespace-pre-wrap', row[ci] === 'no' && 'font-semibold text-red-700', row[ci] === 'yes' && ci > 0 && 'text-emerald-700')}>{fmt(row[ci])}</td>)}
              </tr>
            ))}
          </tbody>
        </table>
        {t.rows.length > MAX && <div className="border-t border-slate-100 px-2 py-1 text-[11px] text-slate-500">Showing {MAX} of {t.rows.length.toLocaleString('en-US')} rows. Send to a sheet for all of them.</div>}
      </div>
    </div>
  );
}

function LabChartView({ chart }: { chart: LabChart }) {
  const data = {
    labels: chart.labels,
    datasets: chart.series.map((s, i) => ({ label: s.name, data: s.values, borderColor: s.color ?? COLORS[i % COLORS.length], backgroundColor: s.color ?? COLORS[i % COLORS.length], borderDash: s.dashed ? [5, 4] : undefined, pointRadius: chart.kind === 'line' ? (s.dashed && chart.series.length > 2 ? 0 : 2.5) : undefined, spanGaps: true, tension: 0, borderWidth: 2 })),
  };
  const options = { responsive: true, maintainAspectRatio: false, animation: false as const, plugins: { legend: { display: chart.series.length > 1, position: 'bottom' as const }, tooltip: { mode: 'index' as const, intersect: false } }, scales: { x: { grid: { display: false } }, y: { beginAtZero: chart.kind === 'bar' } } };
  return (
    <figure className="rounded-lg border border-slate-200 bg-white p-2">
      <figcaption className="mb-1 text-xs font-semibold text-slate-700">{chart.title}</figcaption>
      <div className="h-56">{chart.kind === 'line' ? <Line data={data} options={options} aria-label={chart.title} /> : <Bar data={data} options={options} aria-label={chart.title} />}</div>
    </figure>
  );
}

function VisualsPanel({ q, onClose }: { q: string; onClose: () => void }) {
  const list = MEE_VISUALS.filter(v => !q.trim() || `${v.name} ${v.classic} ${v.words}`.toLowerCase().includes(q.trim().toLowerCase()));
  const add = (type: VisualType) => {
    const s = useStore.getState();
    if (!s.started) { s.toast('Open a workbook with data first, then add the visual on the Analytics page.', 'info'); return; }
    onClose();
    s.setView('report');
    // the report canvas listens for this and adds the visual to the open page
    setTimeout(() => window.dispatchEvent(new CustomEvent<AddVisualDetail>(ADD_VISUAL_EVENT, { detail: { type } })), 120);
  };
  return (
    <div className="space-y-3">
      <div>
        <h3 className="text-base font-semibold text-slate-900">MeeVisuals <span className="ml-1 rounded bg-violet-50 px-1.5 py-0.5 align-middle text-[11px] font-medium text-violet-700">Custom report visuals</span></h3>
        <p className="text-xs text-slate-500">Visuals that other dashboards sell as add-ons. They sit in the Analytics view's visual gallery under MeeVisuals and work with filters, slicers and cross-filtering like the built-in ones.</p>
      </div>
      <div className="grid gap-2 sm:grid-cols-2 lg:grid-cols-3">
        {list.map(v => (
          <button key={v.type} type="button" onClick={() => add(v.type)} className="flex items-start gap-2 rounded-lg border border-slate-200 bg-white p-2.5 text-left hover:border-violet-300 hover:bg-violet-50/50">
            <span className="mt-0.5 rounded-md bg-violet-100 p-1.5 text-violet-700">{VISUAL_ICON[v.type] ?? <BarChart3 className="h-4 w-4" />}</span>
            <span className="min-w-0">
              <span className="block text-sm font-semibold text-slate-800">{v.name}</span>
              <span className="block text-[11px] font-medium text-violet-700">{v.classic}</span>
              <span className="block text-xs text-slate-600">{v.text}</span>
            </span>
          </button>
        ))}
      </div>
      <p className="flex items-center gap-1.5 text-[11px] text-slate-500"><Boxes className="h-3.5 w-3.5" />Click one to add it to the open report page, then drop fields into its wells.</p>
    </div>
  );
}
