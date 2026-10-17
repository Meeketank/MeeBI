// One-click anomaly and trend scan: outliers, spikes and dips, jumps to a new
// level, numbers that move together and yearly or weekly patterns, across
// every table in the workbook.

import { useState } from 'react';
import { Radar, Crosshair, Check } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, EmptyState, cx } from '../common';
import { scanAnomalies, type Anomaly, type AnomalyKind, type AnomalyPoint } from '../../engine/anomaly';
import { useScheduled } from '../report/schedule';

const KIND: Record<AnomalyKind, { label: string; tone: string }> = {
  outlier: { label: 'Outlier', tone: 'bg-red-50 text-red-700 ring-red-200' },
  spike: { label: 'Spike', tone: 'bg-amber-50 text-amber-800 ring-amber-200' },
  dip: { label: 'Dip', tone: 'bg-amber-50 text-amber-800 ring-amber-200' },
  shift: { label: 'Trend shift', tone: 'bg-violet-50 text-violet-700 ring-violet-200' },
  correlation: { label: 'Correlation', tone: 'bg-blue-50 text-blue-700 ring-blue-200' },
  seasonality: { label: 'Seasonality', tone: 'bg-emerald-50 text-emerald-700 ring-emerald-200' },
  weekday: { label: 'Weekly pattern', tone: 'bg-emerald-50 text-emerald-700 ring-emerald-200' },
};

/** Small bar chart of a series with the unusual points in a stronger colour. */
function Bars({ points }: { points: AnomalyPoint[] }) {
  const w = 220, h = 46;
  const vals = points.map(p => p.value);
  const max = Math.max(...vals, 0), min = Math.min(...vals, 0);
  const span = max - min || 1;
  const bw = w / points.length;
  return (
    <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} className="shrink-0" role="img" aria-label="Values, unusual ones highlighted">
      {points.map((p, i) => {
        const y0 = h - ((0 - min) / span) * h, y1 = h - ((p.value - min) / span) * h;
        return <rect key={i} x={i * bw + 0.5} y={Math.min(y0, y1)} width={Math.max(1, bw - 1)} height={Math.max(1, Math.abs(y1 - y0))} rx={1} className={p.flag ? 'fill-red-500' : 'fill-slate-300'}><title>{`${p.label}: ${p.value.toLocaleString(undefined, { maximumFractionDigits: 2 })}`}</title></rect>;
      })}
    </svg>
  );
}

export function AnomalyDialog({ onClose }: { onClose: () => void }) {
  const model = useStore(s => s.model);
  const tables = useStore(s => s.wb.tables.length);
  const bigRows = useStore(s => s.wb.tables.reduce((n, t) => n + (t.big?.rows ?? 0), 0));
  // a big table is scanned over all its rows: DuckDB works out each statistic between passes
  const job = useScheduled('anomalies', () => scanAnomalies(model), true, { big: 6 });
  const found = job.value ?? [];
  const [only, setOnly] = useState<AnomalyKind | 'all'>('all');
  const kinds = [...new Set(found.map(a => a.kind))];
  const shown = only === 'all' ? found : found.filter(a => a.kind === only);
  const go = (a: Anomaly) => {
    const g = a.goto!;
    const s = useStore.getState();
    s.setView('sheet');
    s.setActiveSheet(g.sheetId);
    s.select(g.sheetId, { r: g.r, c: g.c });
    onClose();
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><Radar className="h-4 w-4 text-violet-600" />Anomaly and trend scan</span>} onClose={onClose} width={820}
      footer={<><span className="mr-auto self-center text-xs text-slate-500">{found.length ? `${found.length} finding${found.length > 1 ? 's' : ''} across ${tables} table${tables > 1 ? 's' : ''}. Nothing in your data was changed.` : ''}</span><Btn onClick={onClose}>Close</Btn></>}>
      {job.value === undefined ? (
        <div className="space-y-2 py-2" role="status" aria-label="Scanning">
          <div className="text-sm text-slate-500">Scanning {bigRows ? `all ${bigRows.toLocaleString()} rows` : 'every table'} for outliers, spikes, jumps and patterns…</div>
          {Array.from({ length: 4 }, (_, i) => <div key={i} className="h-16 rounded-lg mb-skeleton" />)}
        </div>
      ) : !found.length ? (
        <EmptyState icon={<Check className="h-6 w-6 text-emerald-600" />} title={tables ? 'Nothing unusual found' : 'No tables yet'}>
          {tables ? 'Checked every number column for outliers, spikes, dips and jumps, every pair of numbers for correlation, and dates for yearly and weekly patterns.' : 'Import data or create a table, then scan it.'}
        </EmptyState>
      ) : (
        <>
          <div className="mb-3 flex flex-wrap gap-1.5" role="tablist" aria-label="Kind of finding">
            {(['all', ...kinds] as const).map(k => (
              <button type="button" role="tab" aria-selected={only === k} key={k} onClick={() => setOnly(k)}
                className={cx('rounded-full px-2.5 py-1 text-xs ring-1', only === k ? 'bg-slate-900 text-white ring-slate-900' : 'bg-white text-slate-600 ring-slate-200 hover:bg-slate-50')}>
                {k === 'all' ? `All ${found.length}` : `${KIND[k].label} ${found.filter(a => a.kind === k).length}`}
              </button>
            ))}
          </div>
          <ul className="max-h-[60vh] space-y-2 overflow-auto">
            {shown.map((a, i) => (
              <li key={a.id} className="anim-rise flex items-start gap-3 rounded-lg border border-slate-200 bg-white p-3" style={{ animationDelay: `${i * 25}ms`, animationFillMode: 'backwards' }}>
                <span className={cx('mt-0.5 shrink-0 rounded-full px-2 py-0.5 text-[10px] font-semibold uppercase ring-1', KIND[a.kind].tone)}>{KIND[a.kind].label}</span>
                <div className="min-w-0 flex-1">
                  <div className="font-medium text-slate-900">{a.title}</div>
                  <div className="text-sm text-slate-600">{a.detail}</div>
                  <div className="mt-0.5 text-xs text-slate-400">{a.table}</div>
                </div>
                {a.series && a.series.length > 1 && <Bars points={a.series} />}
                {a.goto && <Btn size="sm" onClick={() => go(a)} title="Select the cell"><Crosshair className="h-3.5 w-3.5" />Show</Btn>}
              </li>
            ))}
          </ul>
        </>
      )}
    </Modal>
  );
}
