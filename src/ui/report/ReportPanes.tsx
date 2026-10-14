// The right-hand pane of the report editor: settings for the selected visual, or for the page
// and the report theme when nothing is selected.

import { useEffect, useRef, useState, type ReactNode } from 'react';
import { X, Upload, Download, Copy } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Visual, VisualType, ReportPage, Report, ReportTheme } from '../../engine/types';
import { newId } from '../../engine/address';
import { EditableText, Select, Checkbox, Field, TextInput, cx, Btn } from '../common';
import { FieldList, FieldWell } from '../fields';
import { FilterWell } from '../filters';
import { wellsFor, VISUAL_LABEL, MULTIPLES_TYPES, HIGHLIGHT_TYPES } from './visualData';
import { PLAY_TYPES } from '../../engine/reportOps';
import { THEMES, DEFAULT_THEME, parseTheme, themeToJson } from '../../engine/reportTheme';
import { addSlicerToAllPages, syncGroupFor } from '../../engine/reportOps';
import { downloadBlob } from '../../io/exporter';
import { AnalyticsPane, ExtraFormat, ANALYTICS_TYPES } from './ExtraPanes';

export const CONVERTIBLE: VisualType[] = ['column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'line', 'area', 'combo', 'pie', 'donut', 'treemap', 'funnel', 'waterfall', 'table', 'matrix', 'heatmap', 'radar', 'ribbon', 'filledMap', 'map'];
const HOVERABLE: VisualType[] = ['column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'line', 'area', 'combo', 'pie', 'donut', 'treemap', 'scatter', 'waterfall', 'funnel', 'table', 'matrix', 'filledMap', 'map', 'sankey', 'gantt', 'heatmap', 'bullet', 'ribbon', 'boxPlot'];

/** `buttonFormat` is the Format tab of a button (ReportNav.tsx), passed in to keep this file free of it. */
export function VisualPane({ v, report, buttonFormat }: { v: Visual; report: Report; buttonFormat?: ReactNode }) {
  const [tab, setTab] = useState<'data' | 'format' | 'filters' | 'analytics'>(v.type === 'button' ? 'format' : 'data');
  const s = useStore.getState;
  const upd = (fn: (x: Visual) => Visual, label?: string) => s().updateVisual(v.id, fn, label);
  const fmtUpd = (f: Partial<Visual['format']>, label?: string) => upd(x => ({ ...x, format: { ...x.format, ...f } }), label);
  const wells = wellsFor(v.type);
  const fmt = v.format;
  const tooltipPages = report.pages.filter(p => p.tooltip);
  const palette = report.theme?.dataColors ?? DEFAULT_THEME.dataColors;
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
      </div>
      <div className="flex border-b border-slate-200 px-3">
        {(['data', 'format', ...(ANALYTICS_TYPES.includes(v.type) ? ['analytics' as const] : []), 'filters'] as const).map(t => <button type="button" key={t} onClick={() => setTab(t)} className={cx('-mb-px border-b-2 px-3 py-2 text-xs font-medium capitalize', tab === t ? 'border-blue-600 text-blue-700' : 'border-transparent text-slate-500 hover:text-slate-800')}>{t}</button>)}
      </div>
      {tab === 'data' && (
        <div className="flex min-h-0 flex-1 flex-col">
          <div className="max-h-[55%] overflow-auto border-b border-slate-200 p-3">
            {v.type === 'text' && <p className="text-xs text-slate-500">Text boxes have no data. Edit the text in the Format tab.</p>}
            {v.type === 'button' && <p className="text-xs text-slate-500">Buttons have no data. Set what the button does in the Format tab.</p>}
            {wells.category && <FieldWell label={wells.category} role="category" fields={v.category} max={wells.maxCategory} onChange={category => upd(x => ({ ...x, category, format: x.type === 'decomposition' ? { ...x.format, treePath: undefined } : x.format }))} />}
            {wells.series && <FieldWell label={wells.series} role="category" fields={v.series ? [v.series] : []} max={1} onChange={f => upd(x => ({ ...x, series: f[0] }))} />}
            {wells.values && <FieldWell label={wells.values} role="value" fields={v.values} max={wells.maxValues} onChange={values => upd(x => ({ ...x, values }))} />}
            {wells.secondary && <FieldWell label={wells.secondary} role="value" fields={v.secondary ?? []} max={wells.maxSecondary} onChange={secondary => upd(x => ({ ...x, secondary }))} />}
            {MULTIPLES_TYPES.includes(v.type) && <FieldWell label="Small multiples (one chart per value)" role="category" fields={v.multiples ? [v.multiples] : []} max={1} onChange={f => upd(x => ({ ...x, multiples: f[0] }), 'Small multiples')} />}
            {PLAY_TYPES.includes(v.type) && <FieldWell label="Play axis (animate through each value)" role="category" fields={v.play ? [v.play] : []} max={1} hint="Drop a year, month or other field here to step the chart through its values" onChange={f => upd(x => ({ ...x, play: f[0] }), 'Play axis')} />}
            {v.type === 'decomposition' && <p className="text-[11px] text-slate-500">Click the + beside a bar to split it by one of the Explain by fields, or let High value and Low value pick the field that explains the most.</p>}
            {v.type === 'kpi' && <p className="text-[11px] text-slate-500">The KPI shows the latest period on the trend axis, compared with the target and with the period before.</p>}
          </div>
          <div className="min-h-0 flex-1 p-3">
            <div className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Fields: drag into the wells</div>
            <div className="h-[calc(100%-22px)]"><FieldList /></div>
          </div>
        </div>
      )}
      {tab === 'format' && (
        <div className="flex-1 space-y-3 overflow-auto p-3">
          <Field label={v.type === 'button' ? 'Name (in the Selection pane)' : 'Title'}><TextInput value={v.title ?? ''} placeholder="Automatic" onChange={e => upd(x => ({ ...x, title: e.target.value || undefined }), 'Title')} /></Field>
          {v.type === 'button' && buttonFormat}
          {v.type === 'text' && (
            <Field label="Text" hint="Use # for headings and **bold**.">
              <textarea value={fmt.text ?? ''} rows={6} onChange={e => fmtUpd({ text: e.target.value }, 'Text')} className="w-full rounded-md border border-slate-300 p-2 text-sm focus:border-blue-500 focus:outline-none" />
            </Field>
          )}
          {(v.type === 'text' || v.type === 'card' || v.type === 'kpi') && <Field label="Font size"><TextInput type="number" min={10} max={96} value={fmt.fontSize ?? (v.type === 'text' ? 14 : 32)} onChange={e => fmtUpd({ fontSize: +e.target.value || undefined })} /></Field>}
          {(v.type === 'card' || v.type === 'kpi') && <Checkbox checked={!!fmt.lowerIsBetter} onChange={b => fmtUpd({ lowerIsBetter: b }, 'Lower is better')} label="Lower is better (costs, returns, days late)" className="flex" />}
          {v.type === 'slicer' && (
            <>
              <Field label="Style"><Select value={fmt.slicerStyle ?? 'list'} onChange={val => fmtUpd({ slicerStyle: val as 'list' })} options={[{ value: 'list', label: 'Vertical list' }, { value: 'dropdown', label: 'Dropdown' }, { value: 'buttons', label: 'Tiles' }, { value: 'horizontal', label: 'Horizontal tiles' }, { value: 'between', label: 'Between (range of numbers or dates)' }]} /></Field>
              <Checkbox checked={!!fmt.singleSelect} onChange={b => fmtUpd({ singleSelect: b || undefined }, 'Slicer selection')} label="Single select" className="flex" />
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
          {!['text', 'slicer', 'qa', 'button', 'python', 'rScript'].includes(v.type) && (
            <Field label="Number format" hint="Excel format code, e.g. #,##0 or 0.0%. Leave empty to use the field's format.">
              <TextInput className="font-mono" value={fmt.numberFormat ?? ''} placeholder="Automatic" onChange={e => fmtUpd({ numberFormat: e.target.value || undefined })} />
            </Field>
          )}
          {(v.type === 'table' || v.type === 'matrix') && (
            <>
              <Checkbox checked={!!fmt.dataBars} onChange={b => fmtUpd({ dataBars: b, colorScale: b ? false : fmt.colorScale }, 'Data bars')} label="Data bars behind the numbers" className="flex" />
              <Checkbox checked={!!fmt.colorScale} onChange={b => fmtUpd({ colorScale: b, dataBars: b ? false : fmt.dataBars }, 'Colour scale')} label="Colour scale on values" className="flex" />
            </>
          )}
          {v.type === 'matrix' && (
            <>
              <Checkbox checked={fmt.stepped !== false} onChange={b => fmtUpd({ stepped: b }, 'Stepped layout')} label="Stepped layout (indent child rows)" className="flex" />
              <Checkbox checked={fmt.subtotals !== false} onChange={b => fmtUpd({ subtotals: b }, 'Subtotals')} label="Row subtotals" className="flex" />
            </>
          )}
          {v.multiples && MULTIPLES_TYPES.includes(v.type) && <Field label="Small multiples per row"><TextInput type="number" min={1} max={8} placeholder="Automatic" value={fmt.multiplesCols ?? ''} onChange={e => fmtUpd({ multiplesCols: Math.max(0, Math.min(8, +e.target.value)) || undefined })} /></Field>}
          {!['text', 'slicer', 'card', 'multiCard', 'gauge', 'kpi', 'decomposition', 'narrative', 'qa', 'keyInfluencers', 'button', 'python', 'rScript'].includes(v.type) && (
            <>
              {v.type !== 'table' && v.type !== 'matrix' && <Checkbox checked={!!fmt.showLabels} onChange={b => fmtUpd({ showLabels: b })} label="Data labels" className="flex" />}
              {v.type !== 'table' && v.type !== 'matrix' && <Checkbox checked={fmt.showLegend !== false} onChange={b => fmtUpd({ showLegend: b })} label="Legend" className="flex" />}
              {ANALYTICS_TYPES.includes(v.type) && <p className="text-[11px] text-slate-500">Trend lines, forecasts, reference lines and clusters are in the Analytics tab.</p>}
              {v.type !== 'matrix' && (
                <Field label="Sort by">
                  <Select value={v.sort ? `${v.sort.by}:${v.sort.dir}` : ''} onChange={val => upd(x => ({ ...x, sort: val ? { by: val.split(':')[0] as 'value', dir: val.split(':')[1] as 'asc' } : undefined }))}
                    options={[{ value: '', label: 'Automatic' }, { value: 'value:desc', label: 'Value, largest first' }, { value: 'value:asc', label: 'Value, smallest first' }, { value: 'category:asc', label: 'Category, A to Z' }, { value: 'category:desc', label: 'Category, Z to A' }]} />
                </Field>
              )}
              {v.type !== 'matrix' && <Field label="Show top N categories"><TextInput type="number" min={0} placeholder="All" value={v.topN ?? ''} onChange={e => upd(x => ({ ...x, topN: +e.target.value || undefined }))} /></Field>}
              {v.type !== 'table' && v.type !== 'matrix' && (
                <Field group label="Colour (single series)">
                  <div className="flex flex-wrap gap-1">
                    {palette.slice(0, 12).map(c => <button type="button" key={c} onClick={() => fmtUpd({ color: c })} className={cx('h-6 w-6 rounded border-2', fmt.color === c ? 'border-slate-900' : 'border-transparent')} style={{ background: c }} title={c} />)}
                    <button type="button" onClick={() => fmtUpd({ color: undefined })} className="h-6 rounded border border-slate-200 px-2 text-[10px] text-slate-500">Auto</button>
                  </div>
                </Field>
              )}
            </>
          )}
          {!['text', 'narrative', 'button'].includes(v.type) && (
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
          <p className="mb-3 text-xs text-slate-500">Filters here apply only to this visual. Page filters and slicers apply to every visual on the page.</p>
          <FilterWell label="Visual filters" filters={v.type === 'slicer' ? [] : v.filters} onChange={filters => upd(x => ({ ...x, filters }), 'Visual filter')} />
        </div>
      )}
    </>
  );
}

export function PagePane({ page, report }: { page: ReportPage; report: Report }) {
  const s = useStore.getState;
  const [tab, setTab] = useState<'page' | 'theme'>('page');
  useEffect(() => {
    const show = () => setTab('theme');
    window.addEventListener('meebi:theme-tab', show);
    return () => window.removeEventListener('meebi:theme-tab', show);
  }, []);
  const pageType = page.tooltip ? 'tooltip' : page.drillThrough ? 'drill' : 'normal';
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="flex border-b border-slate-200 px-3">
        {(['page', 'theme'] as const).map(t => <button type="button" key={t} onClick={() => setTab(t)} className={cx('-mb-px border-b-2 px-3 py-2 text-xs font-medium capitalize', tab === t ? 'border-blue-600 text-blue-700' : 'border-transparent text-slate-500 hover:text-slate-800')}>{t}</button>)}
      </div>
      {tab === 'theme' ? <ThemeEditor report={report} /> : (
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
            <div className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Fields</div>
            <div className="h-[calc(100%-22px)]"><FieldList /></div>
          </div>
        </>
      )}
    </div>
  );
}

const COLOR_KEYS: [keyof ReportTheme, string][] = [['background', 'Page background'], ['card', 'Visual background'], ['foreground', 'Text'], ['muted', 'Secondary text'], ['border', 'Borders'], ['grid', 'Gridlines'], ['accent', 'Accent'], ['good', 'Good (on target)'], ['bad', 'Bad (off target)']];

function ThemeEditor({ report }: { report: Report }) {
  const s = useStore.getState;
  const theme = report.theme ?? DEFAULT_THEME;
  const file = useRef<HTMLInputElement>(null);
  const set = (t: ReportTheme | undefined, label = 'Report theme') => s().updateReport(report.id, r => ({ ...r, theme: t }), label);
  const edit = (patch: Partial<ReportTheme>) => set({ ...theme, ...patch, name: theme.name.endsWith(' (custom)') ? theme.name : `${theme.name} (custom)` }, 'Edit theme');
  return (
    <div className="min-h-0 flex-1 space-y-3 overflow-auto p-3">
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
      <div className="flex gap-2">
        <Btn size="sm" onClick={() => file.current?.click()} title="Use the colours of a Power BI theme file (.json)"><Upload className="h-3.5 w-3.5" />Import theme</Btn>
        <Btn size="sm" onClick={() => downloadBlob(new Blob([themeToJson(theme)], { type: 'application/json' }), `${theme.name.replace(/[^\w -]+/g, '')}.json`)} title="Save these colours as a theme file that Power BI can also use"><Download className="h-3.5 w-3.5" />Save theme</Btn>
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
    </div>
  );
}
