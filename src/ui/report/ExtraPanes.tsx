// Pane sections for the analytics features and the new visuals: reference lines, trend and
// forecast, clusters, and each new visual's own settings.

import { Plus, X } from 'lucide-react';
import type { Visual, VisualType } from '../../engine/types';
import { Select, Checkbox, Field, TextInput, Btn } from '../common';
import { REF_COLORS } from './analytics';
import { ScriptEditor } from './ScriptVisual';

/** Charts the analytics tab applies to. */
export const ANALYTICS_TYPES: VisualType[] = ['column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea', 'combo', 'comboStacked', 'scatter'];
type Fmt = Visual['format'];
type RefL = NonNullable<Fmt['refLines']>[number];

const KINDS: { value: RefL['kind']; label: string }[] = [
  { value: 'average', label: 'Average' }, { value: 'median', label: 'Median' }, { value: 'percentile', label: 'Percentile' },
  { value: 'constant', label: 'Constant' }, { value: 'min', label: 'Minimum' }, { value: 'max', label: 'Maximum' },
];

export function AnalyticsPane({ v, fmtUpd }: { v: Visual; fmtUpd: (f: Partial<Fmt>, label?: string) => void }) {
  const lines = v.format.refLines ?? [];
  const setLines = (next: RefL[], label = 'Reference line') => fmtUpd({ refLines: next.length ? next : undefined }, label);
  const edit = (i: number, patch: Partial<RefL>) => setLines(lines.map((l, j) => (j === i ? { ...l, ...patch } : l)));
  const canTrend = ['line', 'area', 'column', 'bar', 'combo'].includes(v.type) && !v.series && !v.multiples;
  return (
    <div className="flex-1 space-y-4 overflow-auto p-3">
      <section className="space-y-2">
        <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Reference lines</div>
        {!lines.length && <p className="text-[11px] text-slate-500">Mark the average, the median, a percentile or a fixed number across the chart.</p>}
        {lines.map((l, i) => (
          <div key={i} className="space-y-1.5 rounded-md border border-slate-200 p-2">
            <div className="flex items-center gap-1.5">
              <span className="h-3 w-3 shrink-0 rounded-full" style={{ background: l.color ?? REF_COLORS[i % REF_COLORS.length] }} />
              <div className="flex-1"><Select value={l.kind} onChange={val => edit(i, { kind: val as RefL['kind'] })} options={KINDS} /></div>
              <button type="button" className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700" title="Remove this line" onClick={() => setLines(lines.filter((_, j) => j !== i), 'Remove reference line')}><X className="h-3.5 w-3.5" /></button>
            </div>
            {l.kind === 'constant' && <Field label="Value"><TextInput type="number" value={l.value ?? ''} onChange={e => edit(i, { value: e.target.value === '' ? undefined : +e.target.value })} /></Field>}
            {l.kind === 'percentile' && <Field label="Percentile (0 to 100)"><TextInput type="number" min={0} max={100} value={l.pct ?? 90} onChange={e => edit(i, { pct: Math.max(0, Math.min(100, +e.target.value)) })} /></Field>}
            {v.type === 'scatter' && <Field label="Axis"><Select value={l.axis ?? 'y'} onChange={val => edit(i, { axis: val as 'x' | 'y' })} options={[{ value: 'y', label: 'Y axis (across)' }, { value: 'x', label: 'X axis (up and down)' }]} /></Field>}
            <Field label="Label"><TextInput value={l.label ?? ''} placeholder="Automatic" onChange={e => edit(i, { label: e.target.value || undefined })} /></Field>
            <div className="flex gap-1">{REF_COLORS.map(c => <button type="button" key={c} onClick={() => edit(i, { color: c })} className="h-5 w-5 rounded border-2" style={{ background: c, borderColor: (l.color ?? REF_COLORS[i % REF_COLORS.length]) === c ? '#0f172a' : 'transparent' }} title={c} />)}</div>
          </div>
        ))}
        <Btn size="sm" onClick={() => setLines([...lines, { kind: lines.some(l => l.kind === 'average') ? 'median' : 'average' }], 'Add reference line')}><Plus className="h-3.5 w-3.5" />Add line</Btn>
      </section>
      {canTrend && (
        <section className="space-y-2">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Trend and forecast</div>
          <Checkbox checked={!!v.format.trend} onChange={b => fmtUpd({ trend: b || undefined }, 'Trend line')} label="Trend line (straight line of best fit)" className="flex" />
          <Field label="Forecast periods" hint="Follows the trend. With months or quarters on the axis and two years of data or more, it also repeats the seasonal pattern.">
            <TextInput type="number" min={0} max={36} placeholder="0" value={v.format.forecast ?? ''} onChange={e => fmtUpd({ forecast: Math.max(0, Math.min(36, +e.target.value)) || undefined }, 'Forecast')} />
          </Field>
          {!!v.format.forecast && <Checkbox checked={v.format.band !== false} onChange={b => fmtUpd({ band: b ? undefined : false }, 'Forecast band')} label="Shade the 95% confidence band" className="flex" />}
          {['line', 'area'].includes(v.type) && <Checkbox checked={!!v.format.anomalies} onChange={b => fmtUpd({ anomalies: b ? { sensitivity: 70 } : undefined }, 'Find anomalies')} label="Find anomalies (points outside the expected range)" className="flex" />}
          {v.format.anomalies && <Field label={`Sensitivity: ${v.format.anomalies.sensitivity ?? 70}`} hint="Higher marks more points. The expected range comes from the points around each one, and the seasonal pattern with months or quarters.">
            <input type="range" min={0} max={100} step={5} value={v.format.anomalies.sensitivity ?? 70} onChange={e => fmtUpd({ anomalies: { sensitivity: +e.target.value } }, 'Anomaly sensitivity')} className="w-full" aria-label="Anomaly sensitivity" />
          </Field>}
        </section>
      )}
      {['line', 'column', 'bar', 'combo', 'area'].includes(v.type) && (
        <section className="space-y-2">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Error bars</div>
          <Field label="Range above and below each value">
            <Select value={v.format.errorBars?.kind ?? ''} onChange={k => fmtUpd({ errorBars: k ? { kind: k as 'percent', amount: k === 'percent' ? 10 : k === 'stddev' ? 1 : v.format.errorBars?.amount ?? 0 } : undefined }, 'Error bars')}
              options={[{ value: '', label: 'Off' }, { value: 'percent', label: 'Percent of the value' }, { value: 'value', label: 'A fixed amount' }, { value: 'stddev', label: 'Standard deviations of the series' }]} />
          </Field>
          {v.format.errorBars && <Field label={v.format.errorBars.kind === 'percent' ? 'Percent' : v.format.errorBars.kind === 'stddev' ? 'How many standard deviations' : 'Amount'}><TextInput type="number" min={0} step="any" value={v.format.errorBars.amount ?? ''} onChange={e => fmtUpd({ errorBars: { ...v.format.errorBars!, amount: +e.target.value || 0 } }, 'Error bars')} /></Field>}
        </section>
      )}
      {(v.series || v.multiples) && ['line', 'area', 'column', 'bar', 'combo'].includes(v.type) && <p className="text-[11px] text-slate-500">Trend lines and forecasts need a single series: remove the legend or small multiples field to use them.</p>}
      {v.type === 'scatter' && (
        <section className="space-y-2">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Lines and shading</div>
          <Checkbox checked={!!v.format.trend} onChange={b => fmtUpd({ trend: b || undefined }, 'Trend line')} label="Trend line (straight line of best fit)" className="flex" />
          <Checkbox checked={!!v.format.ratioLine} onChange={b => fmtUpd({ ratioLine: b || undefined }, 'Ratio line')} label="Ratio line (through zero at the overall Y to X ratio)" className="flex" />
          <Checkbox checked={!!v.format.symmetry} onChange={b => fmtUpd({ symmetry: b || undefined }, 'Symmetry shading')} label="Symmetry shading (where Y is above or below X)" className="flex" />
        </section>
      )}
      {v.type === 'scatter' && (
        <section className="space-y-2">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Clusters</div>
          <Field label="Group the dots" hint="k-means on both numbers (scaled so neither outweighs the other). Automatic picks the number of groups that separates them best.">
            <Select value={v.format.clusters === undefined ? '' : String(v.format.clusters)} onChange={val => fmtUpd({ clusters: val === '' ? undefined : val === 'auto' ? 'auto' : +val }, 'Clusters')}
              options={[{ value: '', label: 'Off' }, { value: 'auto', label: 'Automatic' }, ...[2, 3, 4, 5, 6, 7, 8].map(n => ({ value: String(n), label: `${n} clusters` }))]} />
          </Field>
        </section>
      )}
    </div>
  );
}

/** Settings that belong to one of the new visuals. */
export function ExtraFormat({ v, fmtUpd }: { v: Visual; fmtUpd: (f: Partial<Fmt>, label?: string) => void }) {
  switch (v.type) {
    case 'histogram':
      return <Field label="Number of bins" hint="Leave empty to choose them from the spread of the data."><TextInput type="number" min={1} max={200} placeholder="Automatic" value={v.format.bins ?? ''} onChange={e => fmtUpd({ bins: Math.max(0, Math.min(200, +e.target.value)) || undefined }, 'Bins')} /></Field>;
    case 'keyInfluencers':
      return <Field label="Value to explain (text columns)" hint="For a text or yes/no column: which value's share to explain. Empty picks the yes value or the most common one."><TextInput value={v.format.positive ?? ''} placeholder="Automatic" onChange={e => fmtUpd({ positive: e.target.value || undefined }, 'Value to explain')} /></Field>;
    case 'qa':
      return <Field label="Question" hint="People can also type a new question on the visual itself."><TextInput value={v.format.question ?? ''} placeholder="e.g. sales by region" onChange={e => fmtUpd({ question: e.target.value || undefined }, 'Q&A question')} /></Field>;
    case 'python': case 'rScript':
      return <ScriptEditor v={v} fmtUpd={fmtUpd} />;
    case 'bullet':
      return <Checkbox checked={!!v.format.lowerIsBetter} onChange={b => fmtUpd({ lowerIsBetter: b || undefined }, 'Lower is better')} label="Lower is better (costs, days late)" className="flex" />;
    case 'filledMap': case 'map':
      return <p className="text-[11px] text-slate-500">Scroll or use + and - to zoom, drag to move around, double-click to see the whole map. Places are read from the values: country names, ISO codes, US states, or latitude and longitude.</p>;
    default: return null;
  }
}
