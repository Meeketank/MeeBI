// Shows a business answer: the short answer, what stands behind it, what to do,
// and the tables. Nothing is created until the user picks it: a sheet per table,
// or a report page with charts. The original data is never touched.

import { useState } from 'react';
import { Chart as ChartJS, CategoryScale, LinearScale, BarElement, LineElement, PointElement, Tooltip, Legend, type ChartOptions } from 'chart.js';
import { Bar, Line } from 'react-chartjs-2';
import { ChevronDown, ChevronRight, FileSpreadsheet, LayoutDashboard, Lightbulb, ListChecks, Info, AlertTriangle } from 'lucide-react';
import { colorAt } from '../report/visualData';
import { useStore } from '../../store/store';
import { Btn, cx } from '../common';
import { fmt } from '../../engine/format';
import type { Analysis, Lacking, ResultTable } from '../../engine/analyst';
import type { Raw, Table, Visual } from '../../engine/types';

const SHOW_ROWS = 12;

ChartJS.register(CategoryScale, LinearScale, BarElement, LineElement, PointElement, Tooltip, Legend);

function cellText(v: unknown, f?: string): string {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'number') return fmt(v, f ?? (Number.isInteger(v) ? '#,##0' : '#,##0.##'));
  return String(v);
}

/** Put one result table on a new sheet (the original sheet is left alone). */
export function tableToSheet(t: ResultTable): Table | null {
  const grid: Raw[][] = [t.headers, ...t.rows.map(r => r.map(c => (c === undefined ? null : c)))];
  const formats: Record<string, string | undefined> = {};
  t.headers.forEach((h, i) => { if (t.formats?.[i]) formats[h.toLowerCase()] = t.formats[i]; });
  return useStore.getState().createTableFromGrid(t.title.slice(0, 31), grid, formats);
}

/** A report page: the answer as text, then a chart and a table for each result. */
export function analysisToPage(a: Analysis): number {
  const charted = a.tables.filter(t => t.rows.length && t.chart);
  const tables = (charted.length ? charted : a.tables.filter(t => t.rows.length)).slice(0, 4);
  const made = tables.map(t => ({ t, table: tableToSheet(t) })).filter((x): x is { t: ResultTable; table: Table } => !!x.table);
  const s = useStore.getState();
  if (!s.wb.reports.length) s.addReport(); else { s.setActiveReport(s.wb.reports[0].id); s.addPage(); }
  s.updatePage(p => ({ ...p, name: a.title.slice(0, 40) }), 'Name page');
  s.setView('report');
  const text = [a.headline, ...a.findings.slice(0, 3).map(x => `• ${x}`)].join('\n');
  s.addVisual({ type: 'text', title: a.title, format: { text, showLegend: false, showLabels: false }, layout: { x: 0, y: 0, w: 12, h: 3 } });
  made.forEach(({ t, table }, k) => {
    const y = 3 + Math.floor(k / 2) * 8, x = (k % 2) * 6;
    const label = t.headers[t.chart?.label ?? 0], value = t.headers[t.chart?.value ?? 1];
    const v: Partial<Visual> & Pick<Visual, 'type'> = t.chart
      ? { type: t.chart.type ?? 'bar', title: t.title, category: [{ table: table.id, column: label }], values: [value, ...(t.chart.also ?? []).map(k => t.headers[k])].map(h => ({ table: table.id, column: h, agg: 'sum' as const, label: h })), sort: t.chart.type === 'line' || t.chart.also?.length ? { by: 'category', dir: 'asc' } : { by: 'value', dir: 'desc' }, topN: t.chart.type === 'line' ? undefined : 15, format: { showLegend: !!t.chart.also?.length, showLabels: true, numberFormat: t.formats?.[t.chart.value] }, layout: { x, y, w: 6, h: 8 } }
      : { type: 'table', title: t.title, category: [{ table: table.id, column: t.headers[0] }], values: t.headers.filter((_, i) => i > 0 && typeof t.rows[0]?.[i] === 'number').slice(0, 4).map(h => ({ table: table.id, column: h, agg: 'sum' as const, label: h })), layout: { x, y, w: 6, h: 8 } };
    useStore.getState().addVisual(v);
  });
  return made.length;
}

export function AnalysisAnswer({ a, onDone }: { a: Analysis; onDone?: () => void }) {
  const [open, setOpen] = useState<number>(0);
  const [built, setBuilt] = useState<Set<number>>(new Set());
  const [declined, setDeclined] = useState(false);
  // the first table with a chart is drawn right under the answer
  const lead = a.tables.find(t => t.chart && t.rows.length > 1);
  const toSheet = (k: number) => {
    const t = tableToSheet(a.tables[k]);
    if (!t) return;
    setBuilt(b => new Set(b).add(k));
    useStore.getState().toast(`Made a new sheet "${t.name}". Your original data is unchanged.`, 'success');
  };
  const toPage = () => {
    const n = analysisToPage(a);
    useStore.getState().toast(`Made a report page "${a.title}" with ${n} chart${n === 1 ? '' : 's'}; each chart's data is on its own new sheet.`, 'success');
    onDone?.();
  };
  const allSheets = () => {
    let n = 0;
    a.tables.forEach((t, k) => { if (t.rows.length && !built.has(k) && tableToSheet(t)) n++; });
    setBuilt(new Set(a.tables.map((_, k) => k)));
    useStore.getState().toast(`Made ${n} new sheet${n === 1 ? '' : 's'}. Your original data is unchanged.`, 'success');
  };
  return (
    <div className="space-y-3 text-sm">
      <p className="rounded-lg bg-blue-50 p-3 font-medium leading-6 text-slate-800">{a.headline}</p>
      {lead && (
        <div className="rounded-lg border border-slate-200 bg-white">
          <p className="px-3 pt-2 text-xs font-semibold text-slate-700">{lead.title}</p>
          <AnswerChart t={lead} />
        </div>
      )}
      {a.findings.length > 0 && (
        <Section icon={<Lightbulb className="h-4 w-4 text-amber-500" />} title="What the data shows">
          <ul className="list-disc space-y-1 pl-5 text-slate-700">{a.findings.map((x, i) => <li key={i}>{x}</li>)}</ul>
        </Section>
      )}
      {a.actions.length > 0 && (
        <Section icon={<ListChecks className="h-4 w-4 text-emerald-600" />} title="What to do">
          <ol className="list-decimal space-y-1 pl-5 text-slate-700">{a.actions.map((x, i) => <li key={i}>{x}</li>)}</ol>
        </Section>
      )}
      {a.gaps.map((g, i) => <p key={i} className="flex items-start gap-2 rounded-md bg-amber-50 px-2 py-1.5 text-xs text-amber-800"><AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0" />{g}</p>)}
      <div className="space-y-2">
        {a.tables.map((t, k) => (
          <div key={k} className="rounded-lg border border-slate-200 bg-white">
            <div className="flex items-center gap-2 px-3 py-2">
              <button type="button" className="flex min-w-0 flex-1 items-center gap-1.5 text-left font-medium text-slate-800" onClick={() => setOpen(open === k ? -1 : k)} aria-expanded={open === k}>
                {open === k ? <ChevronDown className="h-4 w-4 shrink-0" /> : <ChevronRight className="h-4 w-4 shrink-0" />}
                <span className="truncate">{t.title}</span>
                <span className="shrink-0 text-xs font-normal text-slate-500">{t.rows.length.toLocaleString()} row{t.rows.length === 1 ? '' : 's'}</span>
              </button>
              {t.rows.length > 0 && (built.has(k)
                ? <span className="text-xs text-emerald-700">On a new sheet</span>
                : <Btn size="sm" variant="ghost" onClick={() => toSheet(k)} title="Copy this table to a new sheet"><FileSpreadsheet className="h-3.5 w-3.5" />New sheet</Btn>)}
            </div>
            {open === k && t !== lead && t.chart && t.rows.length > 1 && <AnswerChart t={t} />}
            {open === k && <ResultGrid t={t} />}
          </div>
        ))}
      </div>
      {!declined && a.tables.some(t => t.rows.length) && (
        <div className="flex flex-wrap items-center gap-2 rounded-lg border border-blue-200 bg-blue-50/60 p-3">
          <span className="mr-auto text-slate-700">Do you want this turned into something you can keep?</span>
          <Btn size="sm" variant="primary" onClick={toPage}><LayoutDashboard className="h-3.5 w-3.5" />Report page</Btn>
          <Btn size="sm" onClick={allSheets}><FileSpreadsheet className="h-3.5 w-3.5" />All tables as sheets</Btn>
          <Btn size="sm" variant="ghost" onClick={() => setDeclined(true)}>No thanks</Btn>
        </div>
      )}
      <details className="text-xs text-slate-500">
        <summary className="flex cursor-pointer items-center gap-1"><Info className="h-3.5 w-3.5" />How this was worked out</summary>
        <div className="mt-1 space-y-1 pl-5">
          {a.used.length > 0 && <p>Columns used from {a.table}: {a.used.map(u => `${u.column} as ${u.concept}`).join('; ')}.</p>}
          {a.assumptions.map((x, i) => <p key={i}>{x}</p>)}
        </div>
      </details>
    </div>
  );
}

function Section({ icon, title, children }: { icon: React.ReactNode; title: string; children: React.ReactNode }) {
  return <div><div className="mb-1 flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-slate-500">{icon}{title}</div>{children}</div>;
}

/** The table's chart, drawn right in the answer: the bars or line its numbers call for. */
export function AnswerChart({ t }: { t: ResultTable }) {
  const c = t.chart!;
  const line = c.type === 'line';
  const rows = t.rows.filter(r => typeof r[c.value] === 'number').slice(0, line ? 60 : 15);
  const cols = [c.value, ...(c.also ?? [])];
  const fmtOf = (k: number) => (v: number) => cellText(v, t.formats?.[k]);
  const single = cols.length === 1;
  const data = {
    labels: rows.map(r => { const s = String(r[c.label] ?? ''); return s.length > 28 ? `${s.slice(0, 27)}…` : s; }),
    datasets: cols.map((k, i) => ({
      label: t.headers[k],
      data: rows.map(r => (typeof r[k] === 'number' ? (r[k] as number) : null)),
      backgroundColor: single && !line ? rows.map(r => ((r[k] as number) < 0 ? '#e34948' : colorAt(0))) : colorAt(i),
      borderColor: colorAt(i), borderRadius: 3, pointRadius: line ? 3 : 0, tension: 0,
    })),
  };
  const horizontal = c.type === 'bar';
  const valueAxis = { ticks: { callback: (v: string | number) => fmtOf(c.value)(Number(v)), font: { size: 10 } }, grid: { color: '#eef1f5' } };
  const labelAxis = { ticks: { font: { size: 10 }, autoSkip: true, maxRotation: 0 }, grid: { display: false } };
  const options: ChartOptions<'bar' | 'line'> = {
    responsive: true, maintainAspectRatio: false, animation: false, indexAxis: horizontal ? 'y' : 'x',
    plugins: { legend: { display: !single, position: 'bottom', labels: { boxWidth: 10, font: { size: 11 } } }, tooltip: { callbacks: { label: ctx => `${ctx.dataset.label}: ${fmtOf(cols[ctx.datasetIndex])(Number(ctx.parsed[horizontal ? 'x' : 'y']))}` } } },
    scales: horizontal ? { x: valueAxis, y: labelAxis } : { x: labelAxis, y: valueAxis },
  };
  const height = horizontal ? Math.min(360, 40 + rows.length * 24) : 220;
  return (
    <div className="border-t border-slate-100 px-3 py-2 first:border-t-0" style={{ height }} aria-label={`Chart of ${t.title}`}>
      {line ? <Line data={data as never} options={options as ChartOptions<'line'>} /> : <Bar data={data as never} options={options as ChartOptions<'bar'>} />}
    </div>
  );
}

export function ResultGrid({ t }: { t: ResultTable }) {
  const [all, setAll] = useState(false);
  const rows = all ? t.rows.slice(0, 500) : t.rows.slice(0, SHOW_ROWS);
  const bar = t.chart && t.chart.type !== 'line' ? t.chart.value : -1;
  const max = bar >= 0 ? Math.max(1e-9, ...t.rows.map(r => Math.abs(Number(r[bar]) || 0))) : 1;
  return (
    <div className="border-t border-slate-100">
      <div className="max-h-80 overflow-auto">
        <table className="w-full text-xs">
          <thead className="sticky top-0 bg-slate-50 text-slate-600"><tr>{t.headers.map((h, i) => <th key={i} className="whitespace-nowrap px-2 py-1.5 text-left font-semibold">{h}</th>)}</tr></thead>
          <tbody>
            {rows.map((r, ri) => (
              <tr key={ri} className="border-t border-slate-100">
                {r.map((c, ci) => (
                  <td key={ci} className={cx('px-2 py-1 align-top', typeof c === 'number' ? 'whitespace-nowrap text-right tabular-nums' : 'min-w-[90px]', typeof c === 'number' && c < 0 && 'text-red-600')}>
                    {ci === bar && typeof c === 'number'
                      ? <span className="flex items-center justify-end gap-1.5"><span className={cx('h-2 rounded-sm', c < 0 ? 'bg-red-300' : 'bg-blue-400')} style={{ width: `${Math.max(2, (Math.abs(c) / max) * 60)}px` }} />{cellText(c, t.formats?.[ci])}</span>
                      : cellText(c, t.formats?.[ci])}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {t.rows.length > SHOW_ROWS && <button type="button" className="w-full border-t border-slate-100 py-1 text-xs text-blue-700 hover:bg-blue-50" onClick={() => setAll(!all)}>{all ? 'Show fewer' : `Show all ${t.rows.length.toLocaleString()} rows${t.rows.length > 500 ? ' (first 500 here; the new sheet gets every row)' : ''}`}</button>}
    </div>
  );
}

export function LackingNote({ l, question }: { l: Lacking; question?: string }) {
  return (
    <div className="rounded-lg border border-amber-200 bg-amber-50 p-3 text-sm text-amber-900">
      <p className="font-medium">{l.title}: I can answer this once the data has {l.need.join(' and ')}.</p>
      {question && <p className="mt-1 text-xs">You asked: "{question}"</p>}
      {l.table && <p className="mt-1 text-xs">The closest table, {l.table}, has: {l.have.slice(0, 20).join(', ')}{l.have.length > 20 ? ' and more' : ''}. Renaming a column to say what it holds (for example "Attrition" or "Profit") also helps.</p>}
    </div>
  );
}
