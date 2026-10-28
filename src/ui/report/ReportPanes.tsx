// The right-hand pane of the report editor: settings for the selected visual, or for the page
// and the report theme when nothing is selected.

import { useEffect, useRef, useState, type ReactNode } from 'react';
import { X, Upload, Download, Copy, Trash2, Plus, Calculator, Search } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import type { Visual, VisualType, ReportPage, Report, ReportTheme, FieldRef } from '../../engine/types';
import { newId } from '../../engine/address';
import { EditableText, Select, Checkbox, Field, TextInput, cx, Btn, SidePaneFoldButton } from '../common';
import { FieldList, FieldWell, useFieldCatalog, useDraggedField } from '../fields';
import { FilterWell } from '../filters';
import { wellsFor, VISUAL_LABEL, MULTIPLES_TYPES, HIGHLIGHT_TYPES, TOOLTIP_TYPES } from './visualData';
import { PLAY_TYPES } from '../../engine/reportOps';
import { THEMES, DEFAULT_THEME, parseTheme, themeToJson } from '../../engine/reportTheme';
import { PageDesign } from './pageDesign';
import { addSlicerToAllPages, syncGroupFor } from '../../engine/reportOps';
import { downloadBlob } from '../../io/exporter';
import { AnalyticsPane, ExtraFormat, ANALYTICS_TYPES } from './ExtraPanes';
import { SHAPES } from '../../engine/objects';
import type { ShapeKind } from '../../engine/types';
import { VisualGallery, ADD_VISUAL_EVENT, bestWell, tapField, fieldVisual, type AddVisualDetail } from './visualGallery';
import { SelectionPane } from './ReportNav';
import { supportsTableCalc, tableCalcItems } from './tableCalcMenu';

export const CONVERTIBLE: VisualType[] = ['card', 'kpi', 'gauge', 'goals', 'column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea', 'combo', 'comboStacked', 'pie', 'donut', 'treemap', 'funnel', 'waterfall', 'table', 'matrix', 'heatmap', 'radar', 'ribbon', 'filledMap', 'map'];
const HOVERABLE: VisualType[] = ['column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea', 'combo', 'comboStacked', 'pie', 'donut', 'treemap', 'scatter', 'waterfall', 'funnel', 'table', 'matrix', 'filledMap', 'map', 'sankey', 'gantt', 'heatmap', 'bullet', 'ribbon', 'boxPlot'];

/** `buttonFormat` is the Format tab of a button (ReportNav.tsx), passed in to keep this file free of it. */
export function VisualPane({ v, report, buttonFormat }: { v: Visual; report: Report; buttonFormat?: ReactNode }) {
  const [tab, setTab] = useState<'data' | 'format' | 'filters' | 'analytics'>(v.type === 'button' ? 'format' : 'data');
  const [typesOpen, setTypesOpen] = useState(false);
  const [formatSearch, setFormatSearch] = useState('');
  const matchFmt = (text: string) => !formatSearch.trim() || text.toLowerCase().includes(formatSearch.toLowerCase().trim());
  const s = useStore.getState;
  const upd = (fn: (x: Visual) => Visual, label?: string) => s().updateVisual(v.id, fn, label);
  const fmtUpd = (f: Partial<Visual['format']>, label?: string) => upd(x => ({ ...x, format: { ...x.format, ...f } }), label);
  const wells = wellsFor(v.type);
  const fmt = v.format;
  const tooltipPages = report?.pages ? report.pages.filter(p => p.tooltip) : [];
  const palette = report.theme?.dataColors ?? DEFAULT_THEME.dataColors;
  const page = report?.pages?.find(p => p.visuals.some(x => x.id === v.id));
  const dragged = useDraggedField();
  const best = dragged ? bestWell(v, dragged.field, dragged.type) : null;
  return (
    <>
      <div className="flex items-center gap-2 border-b border-slate-200 px-3 py-2">
        <span className="text-xs font-semibold uppercase tracking-wide text-slate-500">{VISUAL_LABEL[v.type]}</span>
        <div className="flex-1" />
        {CONVERTIBLE.includes(v.type) && (
          <select value={v.type} onChange={e => upd(x => ({ ...x, type: e.target.value as VisualType }), 'Change visual type')} className="rounded border border-slate-200 px-1 py-0.5 text-xs" aria-label="Visual type">
            {CONVERTIBLE.map(t => <option key={t} value={t}>{VISUAL_LABEL[t]}</option>)}
          </select>
        )}
        <button type="button" className="rounded p-1 text-slate-400 hover:bg-slate-100" onClick={() => s().selectVisual(undefined)} title="Close"><X className="h-4 w-4" /></button>
        <SidePaneFoldButton />
      </div>
      <details className="border-b border-slate-200 px-3 py-2" open={typesOpen} onToggle={e => setTypesOpen((e.target as HTMLDetailsElement).open)}>
        <summary className="cursor-pointer select-none text-[11px] font-semibold uppercase tracking-wide text-slate-500">Visualizations: change type</summary>
        <div className="mt-2"><VisualGallery current={v.type} onPick={t => { if (t !== v.type) upd(x => ({ ...x, type: t }), 'Change visual type'); }} /></div>
      </details>
      <div className="flex border-b border-slate-200 px-3">
        {(['data', 'format', ...(ANALYTICS_TYPES.includes(v.type) ? ['analytics' as const] : []), 'filters'] as const).map(t => <button type="button" key={t} onClick={() => setTab(t)} className={cx('-mb-px border-b-2 px-3 py-2 text-xs font-medium capitalize', tab === t ? 'border-blue-600 text-blue-700' : 'border-transparent text-slate-500 hover:text-slate-800')}>{t}</button>)}
      </div>
      {tab === 'data' && (
        <div className="flex min-h-0 flex-1 flex-col">
          <div className="max-h-[55%] overflow-auto border-b border-slate-200 p-3">
            {v.type === 'text' && <p className="text-xs text-slate-500">Text boxes have no data. Edit the text in the Format tab.</p>}
            {v.type === 'button' && <p className="text-xs text-slate-500">Buttons have no data. Set what the button does in the Format tab.</p>}
            {(v.type === 'image' || v.type === 'shape') && <p className="text-xs text-slate-500">{v.type === 'image' ? 'Images' : 'Shapes'} have no data. Set {v.type === 'image' ? 'the picture' : 'the shape and its colours'} in the Format tab.</p>}
            {(v.type === 'kpi' || v.type === 'card') && (
              <button
                type="button"
                onClick={() => useUi.getState().open('derivedKpi', { visualId: v.id, target: 'value' })}
                className="mb-2.5 flex w-full items-center justify-center gap-1.5 rounded-lg border border-violet-200 bg-violet-50/80 px-2.5 py-1.5 text-xs font-semibold text-violet-700 hover:bg-violet-100 shadow-sm transition-all"
              >
                <Calculator className="h-3.5 w-3.5 text-violet-600" />
                + Create Derived KPI (e.g. A1*B2, SUM(A1:A20))
              </button>
            )}
            {wells.category && <FieldWell label={wells.category} suggest={best === 'category'} role="category" fields={v.category} max={wells.maxCategory} onChange={category => upd(x => ({ ...x, category, format: x.type === 'decomposition' ? { ...x.format, treePath: undefined } : x.format }))} />}
            {wells.series && <FieldWell label={wells.series} suggest={best === 'series'} role="category" fields={v.series ? [v.series] : []} max={1} onChange={f => upd(x => ({ ...x, series: f[0] }))} />}
            {v.type === 'map' && (
              <>
                <FieldWell label="Latitude (optional)" suggest={best === 'lat'} role="value" fields={v.secondary?.[0]?.column ? [v.secondary[0]] : []} max={1} hint="A latitude column places each bubble exactly" makeField={(f, t) => (t === 'measure' ? f : { table: f.table, column: f.column, agg: 'avg' })} onChange={f => upd(x => ({ ...x, secondary: f[0] || x.secondary?.[1]?.column ? [f[0] ?? {}, x.secondary?.[1] ?? {}] : undefined }), 'Latitude')} />
                <FieldWell label="Longitude (optional)" suggest={best === 'lon'} role="value" fields={v.secondary?.[1]?.column ? [v.secondary[1]] : []} max={1} hint="And a longitude column" makeField={(f, t) => (t === 'measure' ? f : { table: f.table, column: f.column, agg: 'avg' })} onChange={f => upd(x => ({ ...x, secondary: f[0] || x.secondary?.[0]?.column ? [x.secondary?.[0] ?? {}, f[0] ?? {}] : undefined }), 'Longitude')} />
              </>
            )}
            {wells.values && <FieldWell label={wells.values} suggest={best === 'values'} role="value" fields={v.values} max={wells.maxValues} extraMenu={supportsTableCalc(v) ? i => tableCalcItems(v.values, i, values => upd(x => ({ ...x, values }), 'Table calculation')) : undefined} onChange={values => upd(x => ({ ...x, values, title: x.title && x.values.length === 1 && values.length === 1 && x.title === useStore.getState().model.fieldLabel(x.values[0]) ? undefined : x.title }))} />}
            {wells.secondary && <FieldWell label={wells.secondary} suggest={best === 'secondary'} role="value" fields={v.secondary ?? []} max={wells.maxSecondary} extraMenu={supportsTableCalc(v) && (v.type === 'combo' || v.type === 'comboStacked') ? i => tableCalcItems(v.secondary ?? [], i, secondary => upd(x => ({ ...x, secondary }), 'Table calculation')) : undefined} onChange={secondary => upd(x => ({ ...x, secondary }))} />}
            {v.type === 'scatter' && <FieldWell label="Size (bubbles)" suggest={best === 'size'} role="value" fields={v.size ? [v.size] : []} max={1} onChange={f => upd(x => ({ ...x, size: f[0] }))} />}
            {TOOLTIP_TYPES.includes(v.type) && <FieldWell label="Tooltips (shown on hover)" suggest={best === 'tooltips'} role="value" fields={v.tooltips ?? []} onChange={tooltips => upd(x => ({ ...x, tooltips: tooltips.length ? tooltips : undefined }))} />}
            {(v.type === 'kpi' || v.type === 'card') && (
              <div className="mt-3 border-t border-slate-200/80 pt-2.5">
                <div className="mb-2 flex flex-wrap items-center justify-between gap-1">
                  <span className="text-[11px] font-bold uppercase tracking-wider text-slate-600">Sub-KPI values</span>
                  <button
                    type="button"
                    onClick={() => {
                      const id = newId('skpi');
                      const existing = v.format.subKpis ?? [];
                      upd(x => ({
                        ...x,
                        type: 'kpi',
                        layout: { ...x.layout, h: Math.max(x.layout.h, 4), w: Math.max(x.layout.w, 4) },
                        format: { ...x.format, subKpis: [...existing, { id, title: `Sub-metric ${existing.length + 1}` }] },
                      }), 'Add sub-KPI');
                    }}
                    className="flex shrink-0 items-center gap-1 whitespace-nowrap text-[11px] font-semibold text-blue-600 hover:text-blue-800"
                  >
                    <Plus className="h-3 w-3" />Add subsection
                  </button>
                </div>
                {!(v.format.subKpis?.length) ? (
                  <p className="text-[11px] text-slate-400 italic">No subsections yet. Click &quot;Add subsection&quot; above to show sub-metrics under this KPI.</p>
                ) : (
                  <div className="space-y-2">
                    {v.format.subKpis.map((sub, idx) => (
                      <div key={sub.id} className="rounded-lg border border-slate-200 bg-slate-50/70 p-2 text-xs">
                        <div className="mb-1.5 flex items-center justify-between font-medium text-slate-700">
                          <input
                            type="text"
                            value={sub.title}
                            placeholder={`Sub-metric ${idx + 1}`}
                            onChange={e => {
                              const title = e.target.value;
                              upd(x => ({ ...x, format: { ...x.format, subKpis: (x.format.subKpis ?? []).map(s => s.id === sub.id ? { ...s, title } : s) } }));
                            }}
                            className="bg-transparent font-semibold text-slate-800 focus:outline-none hover:border-b border-blue-400"
                          />
                          <button
                            type="button"
                            onClick={() => upd(x => ({ ...x, format: { ...x.format, subKpis: (x.format.subKpis ?? []).filter(s => s.id !== sub.id) } }), 'Delete sub-KPI')}
                            className="rounded p-0.5 text-slate-400 hover:text-red-600"
                            title="Remove subsection"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                        <FieldWell
                          label={`Value for "${sub.title || `Sub-metric ${idx + 1}`}"`}
                          role="value"
                          fields={sub.field ? [sub.field] : []}
                          max={1}
                          onChange={fields => {
                            const field = fields[0];
                            upd(x => ({
                              ...x,
                              format: {
                                ...x.format,
                                subKpis: (x.format.subKpis ?? []).map(s => s.id === sub.id ? { ...s, field } : s),
                              },
                            }), 'Set sub-KPI field');
                          }}
                        />
                        <div className="mt-1 flex items-center justify-end">
                          <button
                            type="button"
                            onClick={() => useUi.getState().open('derivedKpi', { visualId: v.id, target: 'subKpi' })}
                            className="text-[10px] text-violet-600 hover:text-violet-800 flex items-center gap-1 font-medium"
                          >
                            <Calculator className="h-2.5 w-2.5" />+ Custom formula for this sub-metric
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}
            {MULTIPLES_TYPES.includes(v.type) && <FieldWell label="Small multiples (one chart per value)" role="category" fields={v.multiples ? [v.multiples] : []} max={1} onChange={f => upd(x => ({ ...x, multiples: f[0] }), 'Small multiples')} />}
            {PLAY_TYPES.includes(v.type) && <FieldWell label="Play axis (animate through each value)" suggest={best === 'play'} role="category" fields={v.play ? [v.play] : []} max={1} hint="Drop a year, month or other field here to step the chart through its values" onChange={f => upd(x => ({ ...x, play: f[0] }), 'Play axis')} />}
            {v.type === 'decomposition' && <p className="text-[11px] text-slate-500">Click the + beside a bar to split it by one of the Explain by fields, or let High value and Low value pick the field that explains the most.</p>}
            {v.type === 'kpi' && <p className="text-[11px] text-slate-500 mt-2">The KPI shows the latest period on the trend axis, compared with the target and with the period before.</p>}
          </div>
          <div className="min-h-0 flex-1 p-3">
            <div className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Fields: tap to add, or drag into a well</div>
            <div className="h-[calc(100%-22px)]"><FieldList visualType={v.type} onPick={(f, t) => {
              const next = tapField(v, f, t);
              if (next) upd(() => next, 'Add field');
              else s().toast(`${VISUAL_LABEL[v.type]} has no place for that field.`, 'error');
            }} /></div>
          </div>
        </div>
      )}
      {tab === 'format' && (
        <div className="flex-1 space-y-3 overflow-auto p-3">
          <div className="relative mb-2">
            <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
            <input
              type="text"
              placeholder="Search formatting options…"
              value={formatSearch}
              onChange={e => setFormatSearch(e.target.value)}
              className="w-full rounded-md border border-slate-200 bg-slate-50/70 pl-8 pr-7 py-1 text-xs text-slate-700 placeholder:text-slate-400 focus:border-blue-500 focus:bg-white focus:outline-none"
            />
            {formatSearch && (
              <button type="button" onClick={() => setFormatSearch('')} className="absolute right-2 top-1.5 text-slate-400 hover:text-slate-600">
                <X className="h-3 w-3" />
              </button>
            )}
          </div>
          {matchFmt('title name header') && <Field label={v.type === 'button' ? 'Name (in the Selection pane)' : 'Title'}><TextInput value={v.title ?? ''} placeholder="Automatic" onChange={e => upd(x => ({ ...x, title: e.target.value || undefined }), 'Title')} /></Field>}
          {v.type === 'button' && buttonFormat}
          {v.type === 'image' && (
            <>
              <Field label="Picture address" hint="A web address, or upload a picture from your computer.">
                <TextInput value={fmt.imageUrl?.startsWith('data:') ? '' : fmt.imageUrl ?? ''} placeholder={fmt.imageUrl?.startsWith('data:') ? 'Uploaded picture' : 'https://...'} onChange={e => fmtUpd({ imageUrl: e.target.value || undefined }, 'Image')} />
              </Field>
              <label className="flex cursor-pointer items-center justify-center gap-1.5 rounded-md border border-slate-300 px-2 py-1.5 text-xs text-slate-700 hover:bg-slate-50">
                <Upload className="h-3.5 w-3.5" /> Upload a picture
                <input type="file" accept="image/*" className="hidden" onChange={e => {
                  const file = e.target.files?.[0];
                  if (!file) return;
                  if (file.size > 3_000_000) { s().toast('Pick a picture under 3 MB.', 'error'); return; }
                  const r = new FileReader();
                  r.onload = () => fmtUpd({ imageUrl: String(r.result) }, 'Image');
                  r.readAsDataURL(file);
                  e.target.value = '';
                }} />
              </label>
              <Field label="Fit"><Select value={fmt.imageFit ?? 'contain'} onChange={val => fmtUpd({ imageFit: val as 'contain' }, 'Image fit')} options={[{ value: 'contain', label: 'Fit (keep its shape)' }, { value: 'cover', label: 'Fill (crop to fill)' }, { value: 'fill', label: 'Stretch' }, { value: 'none', label: 'Normal size' }]} /></Field>
            </>
          )}
          {v.type === 'shape' && (
            <>
              <Field label="Shape"><Select value={fmt.shape ?? 'rect'} onChange={val => fmtUpd({ shape: val as ShapeKind }, 'Shape')} options={SHAPES.map(x => ({ value: x.kind, label: x.label }))} /></Field>
              {fmt.shape !== 'line' && <Field label="Fill colour"><input type="color" aria-label="Fill colour" value={fmt.fill ?? '#3b82f6'} onChange={e => fmtUpd({ fill: e.target.value }, 'Shape fill')} className="h-8 w-full cursor-pointer rounded border border-slate-300" /></Field>}
              <Field label="Line colour"><input type="color" aria-label="Line colour" value={fmt.lineColor ?? '#334155'} onChange={e => fmtUpd({ lineColor: e.target.value }, 'Shape line')} className="h-8 w-full cursor-pointer rounded border border-slate-300" /></Field>
              <Field label="Line width"><TextInput type="number" min={0} max={20} value={fmt.lineWidth ?? (fmt.shape === 'line' ? 2 : 0)} onChange={e => fmtUpd({ lineWidth: Math.max(0, +e.target.value || 0) }, 'Shape line')} /></Field>
            </>
          )}
          {v.type === 'text' && (
            <Field label="Text" hint="Use # for headings and **bold**.">
              <textarea value={fmt.text ?? ''} rows={6} onChange={e => fmtUpd({ text: e.target.value }, 'Text')} className="w-full rounded-md border border-slate-300 p-2 text-sm focus:border-blue-500 focus:outline-none" />
            </Field>
          )}
          {(v.type === 'text' || v.type === 'card' || v.type === 'kpi') && <Field label="Font size"><TextInput type="number" min={10} max={96} value={fmt.fontSize ?? (v.type === 'text' ? 14 : 32)} onChange={e => fmtUpd({ fontSize: +e.target.value || undefined })} /></Field>}
          {(v.type === 'card' || v.type === 'kpi' || v.type === 'multiCard') && (
            <Field label="Display units" hint="Auto (Mln / Bln), None (Expanded), or pick a unit">
              <Select
                value={fmt.displayUnits ?? 'auto'}
                onChange={u => fmtUpd({ displayUnits: u as any }, 'Display units')}
                options={[
                  { value: 'auto', label: 'Auto (e.g. 3.4 Mln, 643.23 Bln)' },
                  { value: 'none', label: 'None / Expanded (Full number)' },
                  { value: 'thousands', label: 'Thousands (K)' },
                  { value: 'millions', label: 'Millions (Mln)' },
                  { value: 'billions', label: 'Billions (Bln)' },
                  { value: 'trillions', label: 'Trillions (Trn)' },
                ]}
              />
            </Field>
          )}
          {(v.type === 'card' || v.type === 'kpi') && <Checkbox checked={!!fmt.lowerIsBetter} onChange={b => fmtUpd({ lowerIsBetter: b }, 'Lower is better')} label="Lower is better (costs, returns, days late)" className="flex" />}
          {(v.type === 'kpi' || v.type === 'card') && (
            <div className="rounded-lg border border-slate-200 bg-slate-50/60 p-2.5">
              <div className="mb-2 space-y-1.5">
                <div className="text-xs font-semibold text-slate-700">Sub-KPI subsections</div>
                <div className="flex flex-wrap items-center gap-1">
                  <Btn size="sm" onClick={() => useUi.getState().open('derivedKpi', { visualId: v.id, target: 'subKpi' })} className="border-violet-200 text-violet-700 bg-violet-50 hover:bg-violet-100">
                    <Calculator className="h-3 w-3 text-violet-600" />Derived KPI
                  </Btn>
                  <Btn size="sm" onClick={() => {
                    const id = newId('skpi');
                    const existing = fmt.subKpis ?? [];
                    upd(x => ({
                      ...x,
                      type: 'kpi',
                      layout: { ...x.layout, h: Math.max(x.layout.h, 4), w: Math.max(x.layout.w, 4) },
                      format: { ...x.format, subKpis: [...existing, { id, title: `Sub-metric ${existing.length + 1}` }] }
                    }), 'Add sub-KPI');
                  }}><Plus className="h-3 w-3" />Add sub-KPI</Btn>
                </div>
              </div>
              <p className="mb-2 text-[11px] text-slate-500">Show sub-metrics under the main KPI (e.g. Total 200, Profit 100 on left and Cash 100 on right).</p>
              {(fmt.subKpis ?? []).map((sub, idx) => (
                <div key={sub.id} className="mb-2 rounded border border-slate-200 bg-white p-2 text-xs">
                  <div className="mb-1.5 flex items-center justify-between">
                    <span className="font-medium text-slate-700">Sub-KPI {idx + 1}</span>
                    <button type="button" onClick={() => {
                      fmtUpd({ subKpis: (fmt.subKpis ?? []).filter(x => x.id !== sub.id) }, 'Remove sub-KPI');
                    }} className="rounded p-0.5 text-slate-400 hover:text-red-600"><Trash2 className="h-3 w-3" /></button>
                  </div>
                  <div className="space-y-1.5">
                    <TextInput value={sub.title} placeholder="Title (e.g. Profit, Cash)" onChange={e => {
                      const title = e.target.value;
                      fmtUpd({ subKpis: (fmt.subKpis ?? []).map(x => x.id === sub.id ? { ...x, title } : x) });
                    }} />
                    <select
                      className="w-full rounded border border-slate-200 bg-white px-2 py-1 text-xs"
                      value={sub.field ? (sub.field.measure ? `m:${sub.field.measure}` : `c:${sub.field.table}:${sub.field.column}`) : ''}
                      onChange={e => {
                        const val = e.target.value;
                        let f: FieldRef | undefined;
                        if (val.startsWith('m:')) f = { measure: val.slice(2) };
                        else if (val.startsWith('c:')) {
                          const [, t, col] = val.split(':');
                          f = { table: t, column: col, agg: 'sum' };
                        }
                        fmtUpd({ subKpis: (fmt.subKpis ?? []).map(x => x.id === sub.id ? { ...x, field: f } : x) }, 'Set sub-KPI field');
                      }}
                    >
                      <option value="">Select measure or column…</option>
                      <optgroup label="Measures / Derived KPIs">
                        {s().wb.measures.map(m => (
                          <option key={m.id} value={`m:${m.id}`}>{m.name}</option>
                        ))}
                      </optgroup>
                      {s().wb.tables.map(t => {
                        const ds = s().model.dataset(t.id);
                        return (
                          <optgroup key={t.id} label={t.name}>
                            {(ds?.headers ?? []).map(h => (
                              <option key={h} value={`c:${t.id}:${h}`}>{t.name}[{h}]</option>
                            ))}
                          </optgroup>
                        );
                      })}
                    </select>
                  </div>
                </div>
              ))}
            </div>
          )}
          {v.type === 'slicer' && (
            <>
              <Field label="Style"><Select value={fmt.slicerStyle ?? 'list'} onChange={val => fmtUpd({ slicerStyle: val as 'list' })} options={[{ value: 'list', label: 'Vertical list' }, { value: 'dropdown', label: 'Dropdown' }, { value: 'buttons', label: 'Tiles' }, { value: 'horizontal', label: 'Horizontal tiles' }, { value: 'between', label: 'Between (range of numbers or dates)' }, { value: 'relative', label: 'Relative date (last N days, months, years)' }]} /></Field>
              <Checkbox checked={!!fmt.singleSelect} onChange={b => fmtUpd({ singleSelect: b || undefined }, 'Slicer selection')} label="Single select" className="flex" />
              <Checkbox checked={!!fmt.slicerSearch} onChange={b => fmtUpd({ slicerSearch: b || undefined }, 'Slicer search')} label="Show search bar" className="flex" />
              <Checkbox checked={fmt.slicerSelectAll !== false} onChange={b => fmtUpd({ slicerSelectAll: b }, 'Select all option')} label="Show 'Select All' option" className="flex" />
              <Checkbox checked={!!fmt.allPages} onChange={b => fmtUpd({ allPages: b || undefined }, 'Slicer filters every page')} label="Filter every page of the report" className="flex" />
              <Checkbox checked={!!fmt.syncGroup} onChange={b => fmtUpd({ syncGroup: b ? syncGroupFor(v) : undefined }, 'Sync slicer')} label="Sync with slicers on other pages" className="flex" />
              <p className="text-[11px] text-slate-500">Synced slicers on the same field share one selection on every page.</p>
              <Btn size="sm" disabled={!v.category[0]} onClick={() => {
                const rep = s().wb.reports.find(r => r.id === report.id);
                if (!rep) return;
                const out = addSlicerToAllPages(rep, v.id, () => newId('vz'));
                s().updateReport(rep.id, () => out.report, 'Add slicer to every page');
                s().toast(out.added ? `Slicer added to ${out.added} more page${out.added === 1 ? '' : 's'}, synced with this one.` : 'Every page already has this slicer. It is now synced.', 'success');
              }}><Copy className="h-3.5 w-3.5" />Add to every page, synced</Btn>
            </>
          )}
          <ExtraFormat v={v} fmtUpd={fmtUpd} />
          {v.type === 'gauge' && <Field label="Maximum (when no target field)"><TextInput type="number" value={fmt.target ?? ''} onChange={e => fmtUpd({ target: e.target.value ? +e.target.value : undefined })} /></Field>}
          {!['text', 'image', 'shape', 'slicer', 'qa', 'button', 'python', 'rScript'].includes(v.type) && (
            <Field label="Number format" hint="Excel format code, e.g. #,##0 or 0.0%. Leave empty to use the field's format.">
              <TextInput className="font-mono" value={fmt.numberFormat ?? ''} placeholder="Automatic" onChange={e => fmtUpd({ numberFormat: e.target.value || undefined })} />
            </Field>
          )}
          {v.type === 'table' && <SparklineFormat v={v} fmtUpd={fmtUpd} />}
          {(v.type === 'table' || v.type === 'matrix') && (
            <>
              <Checkbox checked={!!fmt.dataBars} onChange={b => fmtUpd({ dataBars: b, colorScale: b ? false : fmt.colorScale }, 'Data bars')} label="Data bars behind the numbers" className="flex" />
              <Checkbox checked={!!fmt.colorScale} onChange={b => fmtUpd({ colorScale: b, dataBars: b ? false : fmt.dataBars }, 'Colour scale')} label="Colour scale on values" className="flex" />
              <Checkbox checked={!!fmt.diverging} onChange={b => fmtUpd({ diverging: b || undefined }, 'Diverging colours')} label="Diverging colours (red below zero, green above)" className="flex" />
              {v.values.length > 0 && (
                <Field label="Conditional formatting per column" hint="Overrides the settings above for the columns you pick.">
                  {v.values.map((f, i) => {
                    const name = useStore.getState().model.fieldLabel(f);
                    const cur = fmt.cfColumns?.[name] ?? '';
                    return (
                      <div key={i} className="mb-1 flex items-center gap-2 text-xs">
                        <span className="min-w-0 flex-1 truncate" title={name}>{name}</span>
                        <Select value={cur} onChange={val => { const next = { ...(fmt.cfColumns ?? {}) }; if (val) next[name] = val as 'scale'; else delete next[name]; fmtUpd({ cfColumns: Object.keys(next).length ? next : undefined }, 'Conditional formatting'); }}
                          options={[{ value: '', label: 'None' }, { value: 'scale', label: 'Colour scale' }, { value: 'diverging', label: 'Diverging' }, { value: 'bars', label: 'Data bars' }]} />
                      </div>
                    );
                  })}
                </Field>
              )}
            </>
          )}
          {v.type === 'filledMap' && <Checkbox checked={!!fmt.diverging} onChange={b => fmtUpd({ diverging: b || undefined }, 'Diverging colours')} label="Diverging colours (red for losses, green for gains)" className="flex" />}
          {v.type === 'matrix' && (
            <>
              <Checkbox checked={fmt.stepped !== false} onChange={b => fmtUpd({ stepped: b }, 'Stepped layout')} label="Stepped layout (indent child rows)" className="flex" />
              <Checkbox checked={fmt.subtotals !== false} onChange={b => fmtUpd({ subtotals: b }, 'Subtotals')} label="Row subtotals" className="flex" />
            </>
          )}
          {v.multiples && MULTIPLES_TYPES.includes(v.type) && <Field label="Small multiples per row"><TextInput type="number" min={1} max={8} placeholder="Automatic" value={fmt.multiplesCols ?? ''} onChange={e => fmtUpd({ multiplesCols: Math.max(0, Math.min(8, +e.target.value)) || undefined })} /></Field>}
          {!['text', 'image', 'shape', 'slicer', 'card', 'multiCard', 'gauge', 'kpi', 'decomposition', 'narrative', 'qa', 'keyInfluencers', 'button', 'python', 'rScript'].includes(v.type) && (
            <>
              {v.type !== 'table' && v.type !== 'matrix' && <Checkbox checked={!!fmt.showLabels} onChange={b => fmtUpd({ showLabels: b })} label={v.type === 'scatter' ? 'Category labels (the name beside each dot)' : 'Data labels'} className="flex" />}
              {v.type === 'scatter' && <Checkbox checked={!!fmt.logX} onChange={b => fmtUpd({ logX: b || undefined }, 'Log scale')} label="Logarithmic X axis" className="flex" />}
              {v.type === 'scatter' && <Checkbox checked={!!fmt.logY} onChange={b => fmtUpd({ logY: b || undefined }, 'Log scale')} label="Logarithmic Y axis" className="flex" />}
              {v.type !== 'table' && v.type !== 'matrix' && <Checkbox checked={fmt.showLegend !== false} onChange={b => fmtUpd({ showLegend: b })} label="Legend" className="flex" />}
              {ANALYTICS_TYPES.includes(v.type) && <p className="text-[11px] text-slate-500">Trend lines, forecasts, reference lines and clusters are in the Analytics tab.</p>}
              {v.type !== 'matrix' && (
                <Field label="Sort by">
                  <Select value={v.sort ? `${v.sort.by}:${v.sort.dir}` : ''} onChange={val => upd(x => ({ ...x, sort: val ? { by: val.split(':')[0] as 'value', dir: val.split(':')[1] as 'asc' } : undefined }))}
                    options={[{ value: '', label: 'Automatic' }, { value: 'value:desc', label: 'Value, largest first' }, { value: 'value:asc', label: 'Value, smallest first' }, { value: 'category:asc', label: 'Category, A to Z' }, { value: 'category:desc', label: 'Category, Z to A' }]} />
                </Field>
              )}
              {v.type !== 'matrix' && <Field label="Show top N categories"><TextInput type="number" min={0} placeholder="All" value={v.topN ?? ''} onChange={e => upd(x => ({ ...x, topN: +e.target.value || undefined }))} /></Field>}
              {v.type !== 'table' && v.type !== 'matrix' && matchFmt('colour color multi vary palette') && (
                <div className="space-y-2 border-t border-slate-100 pt-2">
                  <Checkbox
                    checked={!!fmt.varyColors}
                    onChange={b => fmtUpd({ varyColors: b || undefined }, 'Vary colours')}
                    label="Vary colours by category (multi-colour)"
                    className="flex font-medium text-xs text-slate-700"
                  />
                  <p className="text-[11px] text-slate-400">Cycles distinct palette colours across every bar or data point, matching Excel & Power BI.</p>
                  <Field group label={fmt.varyColors ? "Palette / Base colour" : "Colour (single series)"}>
                    <div className="flex flex-wrap gap-1">
                      {palette.slice(0, 12).map(c => <button type="button" key={c} onClick={() => fmtUpd({ color: c })} className={cx('h-6 w-6 rounded border-2', fmt.color === c ? 'border-slate-900' : 'border-transparent')} style={{ background: c }} title={c} />)}
                      <button type="button" onClick={() => fmtUpd({ color: undefined })} className="h-6 rounded border border-slate-200 px-2 text-[10px] text-slate-500">Auto</button>
                    </div>
                  </Field>
                </div>
              )}
              {matchFmt('shadow border radius effects container') && (
                <div className="space-y-2.5 rounded-lg border border-slate-200 bg-slate-50/50 p-2.5">
                  <span className="text-[11px] font-bold uppercase tracking-wider text-slate-600">Visual container effects</span>
                  <Field label="Drop shadow">
                    <Select
                      value={fmt.shadow ?? 'soft'}
                      onChange={val => fmtUpd({ shadow: val as 'none' }, 'Card shadow')}
                      options={[
                        { value: 'none', label: 'None' },
                        { value: 'soft', label: 'Soft shadow' },
                        { value: 'medium', label: 'Medium shadow' },
                        { value: 'strong', label: 'Strong shadow' },
                      ]}
                    />
                  </Field>
                  <Field label="Corner radius">
                    <div className="flex items-center gap-2">
                      <input
                        type="range"
                        min={0}
                        max={24}
                        step={2}
                        value={fmt.borderRadius ?? 12}
                        onChange={e => fmtUpd({ borderRadius: Number(e.target.value) }, 'Border radius')}
                        className="flex-1 accent-blue-600"
                      />
                      <span className="text-xs text-slate-500 w-8 text-right font-mono">{fmt.borderRadius ?? 12}px</span>
                    </div>
                  </Field>
                </div>
              )}
            </>
          )}
          {!['text', 'image', 'shape', 'narrative', 'button'].includes(v.type) && (
            <Field label="When another visual is clicked" hint={`Filter: this visual shows only what was clicked.${HIGHLIGHT_TYPES.includes(v.type) ? ' Highlight: every bar stays, faded, with the part that matches the click picked out (one value, no legend).' : ''} Ignore: it keeps showing everything.`}>
              <Select value={fmt.interactions ?? 'filter'} onChange={val => fmtUpd({ interactions: val === 'filter' ? undefined : val as 'none' | 'highlight' }, 'Interactions')}
                options={[{ value: 'filter', label: 'Filter' }, ...(HIGHLIGHT_TYPES.includes(v.type) || fmt.interactions === 'highlight' ? [{ value: 'highlight', label: 'Highlight' }] : []), { value: 'none', label: 'Ignore' }]} />
            </Field>
          )}
          {HOVERABLE.includes(v.type) && (
            <Field label="Tooltip page" hint={tooltipPages.length ? 'Shown when hovering over a bar, slice or row, filtered to it.' : 'Make a page into a tooltip page in its page settings first.'}>
              <Select value={fmt.tooltipPage ?? ''} onChange={val => fmtUpd({ tooltipPage: val || undefined }, 'Tooltip page')} options={[{ value: '', label: 'Standard tooltip' }, ...tooltipPages.map(p => ({ value: p.id, label: p.name }))]} />
            </Field>
          )}
        </div>
      )}
      {tab === 'analytics' && <AnalyticsPane v={v} fmtUpd={fmtUpd} />}
      {tab === 'filters' && (
        <div className="flex-1 overflow-auto p-3">
          <p className="mb-3 text-xs text-slate-500">Click a field to filter it: tick items (Basic), set conditions such as contains or greater than (Advanced), keep the Top N, or a relative date range. A measure such as Sales keeps the items whose value passes.</p>
          {v.type !== 'slicer' && <FilterWell label="Filters on this visual" filters={v.filters} allowMeasures suggested={[...v.category, ...(v.series ? [v.series] : []), ...v.values, ...(v.secondary ?? [])].filter(f => f.measure || f.column)} onChange={filters => upd(x => ({ ...x, filters }), 'Visual filter')} />}
          {page && <FilterWell label="Filters on this page" filters={page.filters} hint="Drag fields here to filter every visual on this page" onChange={filters => s().updatePage(p => ({ ...p, filters }), 'Page filter')} />}
          <FilterWell label="Filters on all pages" filters={report.filters ?? []} hint="Drag fields here to filter the whole report" onChange={filters => s().updateReport(report.id, r => ({ ...r, filters: filters.length ? filters : undefined }), 'Report filter')} />
        </div>
      )}
    </>
  );
}

export function PagePane({ page, report }: { page: ReportPage; report: Report }) {
  const s = useStore.getState;
  const [tab, setTab] = useState<'page' | 'visuals' | 'layers' | 'theme'>('page');
  useEffect(() => {
    const show = () => setTab('theme');
    window.addEventListener('meebi:theme-tab', show);
    return () => window.removeEventListener('meebi:theme-tab', show);
  }, []);
  const pageType = page.tooltip ? 'tooltip' : page.drillThrough ? 'drill' : 'normal';
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="flex items-center border-b border-slate-200 px-3">
        {(['page', 'visuals', 'layers', 'theme'] as const).map(t => <button type="button" key={t} onClick={() => setTab(t)} className={cx('-mb-px border-b-2 px-3 py-2 text-xs font-medium capitalize', tab === t ? 'border-blue-600 text-blue-700' : 'border-transparent text-slate-500 hover:text-slate-800')}>{t === 'theme' ? 'design' : t === 'layers' ? 'selection' : t}</button>)}
        <div className="flex-1" />
        <SidePaneFoldButton />
      </div>
      {tab === 'visuals' ? (
        <div className="min-h-0 flex-1 overflow-y-auto p-3">
          <p className="mb-2 text-[11px] text-slate-500">Click a visual to add it, or drag it onto the page. You can also drag a field straight onto the page or onto a visual.</p>
          <VisualGallery onPick={t => window.dispatchEvent(new CustomEvent<AddVisualDetail>(ADD_VISUAL_EVENT, { detail: { type: t } }))} />
        </div>
      ) : tab === 'layers' ? (
        <SelectionPane page={page} nameOf={v => v.title || VISUAL_LABEL[v.type]} onClose={() => setTab('page')} />
      ) : tab === 'theme' ? <ThemeEditor report={report} page={page} /> : (
        <>
          <div className="space-y-2 border-b border-slate-200 p-3">
            <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Page</div>
            <EditableText value={page.name} onChange={n => s().updatePage(p => ({ ...p, name: n }), 'Rename page')} className="text-sm font-medium text-slate-800" />
            <Field label="Page type">
              <Select value={pageType} onChange={val => s().updatePage(p => ({ ...p, tooltip: val === 'tooltip' || undefined, drillThrough: val === 'drill' ? p.drillThrough ?? [] : undefined }), 'Page type')}
                options={[{ value: 'normal', label: 'Normal page' }, { value: 'drill', label: 'Drill-through page (details for one item)' }, { value: 'tooltip', label: 'Tooltip page (shown on hover)' }]} />
            </Field>
            {pageType === 'drill' && (
              <>
                <FieldWell label="Drill-through fields" role="category" fields={page.drillThrough ?? []} onChange={f => s().updatePage(p => ({ ...p, drillThrough: f }), 'Drill-through fields')} />
                <p className="text-[11px] text-slate-500">Right-click a bar, slice or row of one of these fields on another page and choose Drill through to open this page for just that item.</p>
              </>
            )}
            {pageType === 'tooltip' && <p className="text-[11px] text-slate-500">Keep this page small (a few visuals). Choose it as the Tooltip page in a visual's Format tab; hovering that visual shows this page, filtered to the point under the pointer.</p>}
            <Checkbox checked={!!page.hidden} onChange={b => s().updatePage(p => ({ ...p, hidden: b || undefined }), 'Hide page')} label="Hide this page when presenting" className="flex" />
          </div>
          <div className="border-b border-slate-200 p-3">
            <FilterWell label="Filters on this page" filters={page.filters} onChange={filters => s().updatePage(p => ({ ...p, filters }), 'Page filter')} />
            <FilterWell label="Filters on all pages" filters={report.filters ?? []} hint="Drag columns here to filter the whole report" onChange={filters => s().updateReport(report.id, r => ({ ...r, filters: filters.length ? filters : undefined }), 'Report filter')} />
            <p className="text-[11px] text-slate-500">Tip: click a bar, slice or table row to filter the page; Ctrl+click to pick several; click again to clear.</p>
          </div>
          <div className="min-h-0 flex-1 p-3">
            <div className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Fields: tap one to make a chart</div>
            <div className="h-[calc(100%-22px)]"><FieldList onPick={(f, t) => { const made = fieldVisual(f, t); window.dispatchEvent(new CustomEvent<AddVisualDetail>(ADD_VISUAL_EVENT, { detail: { type: made.type, patch: made.patch } })); }} /></div>
          </div>
        </>
      )}
    </div>
  );
}

const COLOR_KEYS: [keyof ReportTheme, string][] = [['background', 'Page background'], ['card', 'Visual background'], ['foreground', 'Text'], ['muted', 'Secondary text'], ['border', 'Borders'], ['grid', 'Gridlines'], ['accent', 'Accent'], ['good', 'Good (on target)'], ['bad', 'Bad (off target)']];

function ThemeEditor({ report, page }: { report: Report; page: ReportPage }) {
  const s = useStore.getState;
  const theme = report.theme ?? DEFAULT_THEME;
  const file = useRef<HTMLInputElement>(null);
  const set = (t: ReportTheme | undefined, label = 'Report theme') => s().updateReport(report.id, r => ({ ...r, theme: t }), label);
  const edit = (patch: Partial<ReportTheme>) => set({ ...theme, ...patch, name: theme.name.endsWith(' (custom)') ? theme.name : `${theme.name} (custom)` }, 'Edit theme');
  return (
    <div className="min-h-0 flex-1 space-y-3 overflow-auto p-3">
      <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Themes</div>
      <div className="grid grid-cols-2 gap-2">
        {THEMES.map(t => (
          <button type="button" key={t.name} onClick={() => set(t.name === DEFAULT_THEME.name ? undefined : t)}
            className={cx('rounded-lg border p-2 text-left', theme.name === t.name ? 'border-blue-600 ring-2 ring-blue-600/20' : 'border-slate-200 hover:border-slate-300')}>
            <div className="mb-1.5 flex h-8 items-end gap-0.5 rounded p-1" style={{ background: t.background }}>
              {t.dataColors.slice(0, 6).map((c, i) => <span key={c} className="flex-1 rounded-sm" style={{ background: c, height: `${40 + ((i * 37) % 60)}%` }} />)}
            </div>
            <div className="truncate text-xs font-medium text-slate-700">{t.name}</div>
          </button>
        ))}
      </div>
      <div className="flex flex-wrap gap-2">
        <Btn size="sm" onClick={() => file.current?.click()} title="Browse for a Power BI theme file (.json)"><Upload className="h-3.5 w-3.5" />Browse for themes</Btn>
        <Btn size="sm" onClick={() => downloadBlob(new Blob([themeToJson(theme)], { type: 'application/json' }), `${theme.name.replace(/[^\w -]+/g, '')}.json`)} title="Save these colours as a theme file that Power BI can also use"><Download className="h-3.5 w-3.5" />Save current theme</Btn>
        <input ref={file} type="file" accept=".json,application/json" className="hidden" onChange={async e => {
          const f = e.target.files?.[0]; e.target.value = '';
          if (!f) return;
          const t = parseTheme(await f.text());
          if (typeof t === 'string') { s().toast(t, 'error'); return; }
          set(t, 'Import theme');
          s().toast(`Theme "${t.name}" applied.`, 'success');
        }} />
      </div>
      <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Data colours</div>
      <div className="flex flex-wrap gap-1.5">
        {theme.dataColors.map((c, i) => (
          <label key={i} className="relative h-7 w-7 cursor-pointer overflow-hidden rounded border border-slate-200" style={{ background: c }} title={`Colour ${i + 1}: ${c}`}>
            <input type="color" value={c} onChange={e => edit({ dataColors: theme.dataColors.map((x, j) => (j === i ? e.target.value : x)) })} className="absolute inset-0 cursor-pointer opacity-0" />
          </label>
        ))}
      </div>
      <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">Page and visuals</div>
      <div className="space-y-1.5">
        {COLOR_KEYS.map(([k, label]) => (
          <label key={k} className="flex items-center justify-between gap-2 text-xs text-slate-700">
            <span>{label}</span>
            <span className="relative h-6 w-10 overflow-hidden rounded border border-slate-200" style={{ background: theme[k] as string }}>
              <input type="color" value={theme[k] as string} onChange={e => edit({ [k]: e.target.value } as Partial<ReportTheme>)} className="absolute inset-0 cursor-pointer opacity-0" aria-label={label} />
            </span>
          </label>
        ))}
        <Checkbox checked={!!theme.dark} onChange={b => edit({ dark: b })} label="Dark theme (light text on dark visuals)" className="flex" />
      </div>
      <div className="border-t border-slate-200 pt-3"><PageDesign page={page} theme={theme} /></div>
    </div>
  );
}

/** Table sparklines: a small chart of a value over time in each row (Power BI's "Add a sparkline"). */
function SparklineFormat({ v, fmtUpd }: { v: Visual; fmtUpd: (f: Partial<Visual['format']>, label?: string) => void }) {
  const catalog = useFieldCatalog();
  const model = useStore(s => s.model);
  const sp = v.format.sparkline;
  const tableId = v.category[0]?.table ?? v.values[0]?.table;
  const dates = catalog.find(c => c.table.id === tableId)?.columns.filter(c => c.type === 'date') ?? [];
  if (!v.values.length || !dates.length) return null;
  const valueKey = (f: FieldRef) => JSON.stringify([f.table, f.column, f.measure, f.agg]);
  const set = (patch: Partial<NonNullable<Visual['format']['sparkline']>>) => fmtUpd({ sparkline: { value: sp?.value ?? v.values[0], date: sp?.date ?? { table: tableId, column: dates[0].name }, ...patch } }, 'Sparkline');
  return (
    <div className="space-y-2 rounded-md border border-slate-200 p-2">
      <Checkbox checked={!!sp} onChange={b => (b ? set({}) : fmtUpd({ sparkline: undefined }, 'Sparkline'))} label="Sparkline column (each row's trend over time)" className="flex" />
      {sp && (
        <>
          <Field label="Value"><Select value={valueKey(sp.value)} onChange={k => { const f = v.values.find(x => valueKey(x) === k); if (f) set({ value: f }); }} options={v.values.map(f => ({ value: valueKey(f), label: model.fieldLabel(f) }))} /></Field>
          <Field label="Over"><Select value={sp.date.column ?? ''} onChange={c => set({ date: { table: tableId, column: c } })} options={dates.map(d => ({ value: d.name, label: d.name }))} /></Field>
          <Field label="By"><Select value={sp.level ?? 'yearMonth'} onChange={l => set({ level: l as 'yearMonth' })} options={[{ value: 'yearMonth', label: 'Month' }, { value: 'quarter', label: 'Quarter' }, { value: 'year', label: 'Year' }]} /></Field>
          <Field label="Chart"><Select value={sp.kind ?? 'line'} onChange={k => set({ kind: k as 'line' })} options={[{ value: 'line', label: 'Line' }, { value: 'column', label: 'Column' }]} /></Field>
        </>
      )}
    </div>
  );
}
