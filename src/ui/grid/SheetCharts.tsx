// Excel-style charts that float over the cells of a sheet. Each chart reads
// a cell range, redraws when the cells change, and can be moved, resized,
// edited (type, title, range, legend, labels, trendline) and deleted.

import { panesFor, toolbarTop, toolbarRight, placeInView, type ObjPane } from './objectPanes';
import { useEffect, useMemo, useRef, useState } from 'react';
import { Chart as ChartJS, type ChartConfiguration } from 'chart.js';
import { Chart } from 'react-chartjs-2';
import { Pencil, Trash2, BarChart3 } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Sheet, SheetChart, SheetChartType, Range, Workbook, SummarizeFn, ChartMeasure, ChartSummary } from '../../engine/types';
import type { CalcEngine } from '../../engine/calc';
import { chartData, defaultSeriesInRows, recommendChart, tightRange, suggestSummary, summarizeData, summaryTitle, dataForChart, rangeHeaders, numericColumns, SUMMARIZE_LABEL, type CellReader } from '../../engine/sheetChart';
import { getStyle, currentRegion, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, addSheet, usedExtent } from '../../engine/workbook';
import { formatValue, isDateFormat } from '../../engine/format';
import { newId, rangeToA1, parseRange } from '../../engine/address';
import { Modal, Btn, Select, TextInput, Field, Checkbox, cx } from '../common';
import { chartConfig, CHART_TYPES, CHART_FAMILIES, CHART_PALETTES, CHART_LABEL, ONE_VALUE, NESTED, DISTRIBUTION } from './chartConfig';
import { ChartThumb } from './ChartThumb';
import type { SheetChartData } from '../../engine/sheetChart';

export { chartConfig, CHART_TYPES } from './chartConfig';

export function readerFor(wb: Workbook, engine: CalcEngine, sheetId: string): CellReader {
  const sheet = wb.sheets.find(s => s.id === sheetId);
  return {
    value: (r, c) => engine.getValue(sheetId, r, c),
    text: (r, c) => { const v = engine.getValue(sheetId, r, c); return sheet ? formatValue(v, getStyle(sheet, r, c)?.nf).text : String(v ?? ''); },
    isDate: (r, c) => typeof engine.getValue(sheetId, r, c) === 'number' && !!sheet && isDateFormat(getStyle(sheet, r, c)?.nf),
  };
}

/** The automatic title of a chart built from fields. */
export function chartHeading(read: CellReader, ch: SheetChart): string {
  const s = ch.summarize!;
  const hs = rangeHeaders(read, tightRange(read, ch.source.range));
  if (ch.type === 'histogram') return `Distribution of ${hs[s.value ?? s.by] ?? 'values'}`;
  if (ch.type === 'boxWhisker') return s.value !== undefined && s.by !== s.value ? `Spread of ${hs[s.value]} by ${hs[s.by]}` : `Spread of ${hs[s.value ?? s.by] ?? 'values'}`;
  return summaryTitle(read, ch.source.range, s);
}

/** Render a chart to a PNG data URL (for xlsx export). */
export function chartToPng(ch: SheetChart, d: SheetChartData, width: number, height: number): string {
  const canvas = document.createElement('canvas');
  canvas.width = width * 2; canvas.height = height * 2;
  const cfg = chartConfig(ch, d, true);
  const plugins = [{ id: 'bg', beforeDraw: (c: ChartJS) => { c.ctx.save(); c.ctx.fillStyle = '#fff'; c.ctx.fillRect(0, 0, c.width, c.height); c.ctx.restore(); } }];
  const heading = ch.title ?? (ch.summarize ? (() => { const st = useStore.getState(); return chartHeading(readerFor(st.wb, st.engine, ch.source.sheetId), ch); })() : undefined);
  if (heading) (cfg.options as Record<string, unknown>).plugins = { ...(cfg.options!.plugins as object), title: { display: true, text: heading, font: { size: 14, weight: 'bold' }, color: '#0f172a' } };
  (cfg.options as Record<string, unknown>).devicePixelRatio = 2;
  const chart = new ChartJS(canvas, { ...cfg, plugins } as ChartConfiguration);
  const url = canvas.toDataURL('image/png');
  chart.destroy();
  return url;
}

/** Where a new chart goes: to the right of the data like Excel, or into view when that spot is off-screen. */
function placeNear(sheet: Sheet, rg: Range, w: number, h: number) {
  let x = 0, y = 0;
  for (let c = 0; c <= rg.c2; c++) if (!sheet.hiddenCols[c]) x += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
  for (let r = 0; r < rg.r1; r++) if (!sheet.hiddenRows[r]) y += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  return placeInView(x + 24, y + 8, w, h);
}

/** Insert → Chart. Uses the selection (or the data around the active cell). */
export function insertChart(type: SheetChartType | 'recommended', onNewSheet = false) {
  const s = useStore.getState();
  // a big table's chart is a report visual worked out by DuckDB over every row, not over the preview
  if (s.wb.tables.some(t => t.big && t.sheetId === s.activeSheetId)) { void import('../report/quick').then(m => m.quickChartFromSelection()); return; }
  const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  const picked = s.selectedRange(sheet.id);
  const single = picked.r1 === picked.r2 && picked.c1 === picked.c2;
  let rg = single ? currentRegion(sheet, picked.r1, picked.c1) : picked;
  // whole columns/rows: keep to the used area, skipping empty rows above the headings
  const used = usedExtent(sheet);
  rg = { r1: rg.r1, c1: rg.c1, r2: Math.min(rg.r2, Math.max(rg.r1, used.rows - 1)), c2: Math.min(rg.c2, Math.max(rg.c1, used.cols - 1)) };
  const read = readerFor(s.wb, s.engine, sheet.id);
  rg = tightRange(read, rg);
  const place = (chart: SheetChart) => {
    if (onNewSheet) {
      let created = '';
      s.commit('Insert chart sheet', wb => {
        const r = addSheet(wb, `Chart${(wb.sheets.filter(x => /^Chart\d+$/.test(x.name)).length || 0) + 1}`, []);
        created = r.sheet.id;
        return { ...r.wb, sheets: r.wb.sheets.map(x => (x.id === created ? { ...x, charts: [{ ...chart, x: 16, y: 16, w: 900, h: 520 }] } : x)) };
      });
      s.setActiveSheet(created);
    } else {
      const at = placeNear(sheet, rg, chart.w, chart.h);
      s.updateSheet(sheet.id, sh => ({ ...sh, charts: [...(sh.charts ?? []), { ...chart, ...at }] }), 'Insert chart');
    }
    window.dispatchEvent(new CustomEvent('meebi:chart-selected', { detail: chart.id }));
  };
  // nothing picked: an empty chart the person fills in from Edit (it never guesses on its own)
  const blank = () => {
    const chart: SheetChart = { id: newId('ch'), type: type === 'recommended' ? 'column' : type, source: { sheetId: sheet.id, range: rg }, x: 0, y: 0, w: 520, h: 290, blank: true };
    place(chart);
    setTimeout(() => window.dispatchEvent(new CustomEvent('meebi:chart-edit', { detail: chart.id })), 60);
  };
  if (single && type !== 'recommended') { blank(); return; }
  // a text column (e.g. Category) is counted per value; text + numbers with repeats is totalled per value
  // (charts of raw numbers, XY points and prices use the cells as they are laid out)
  const laidOut = type !== 'recommended' && (DISTRIBUTION.has(type) || type === 'scatter' || type === 'scatterLines' || type === 'bubble' || type === 'stock');
  let summarize = laidOut ? undefined : suggestSummary(read, rg) ?? undefined;
  if (summarize && rg.c1 === rg.c2) {
    // one column selected: use the whole table/region around it, so the chart can also sum or average other columns
    const t = s.wb.tables.find(x => x.sheetId === sheet.id && rg.c1 >= x.c1 && rg.c1 <= x.c2 && rg.r2 >= x.headerRow && rg.r1 <= x.endRow);
    const wide = t ? { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 } : tightRange(read, currentRegion(sheet, Math.min(rg.r2, rg.r1 + 1), rg.c1));
    if (wide.c2 > wide.c1) { summarize = { ...summarize, by: rg.c1 - wide.c1 }; rg = wide; }
  }
  const d = type !== 'recommended' && DISTRIBUTION.has(type) ? dataForChart(read, { type, source: { range: rg } }) : summarize ? summarizeData(read, rg, summarize) : chartData(read, rg, defaultSeriesInRows(rg));
  if (!d.series.length || d.series.every(x => x.values.every(v => v === null))) { blank(); return; }
  const longLabels = d.categories.some(c => c.length > 12) || d.categories.length > 8;
  const kind = type !== 'recommended' ? type : summarize ? (longLabels ? 'bar' : 'column') : recommendChart(read, rg);
  const tall = summarize && (kind === 'bar' || kind === 'funnel') ? Math.min(560, 120 + d.categories.length * 26) : kind === 'kpi' ? 200 : 290;
  const chart: SheetChart = {
    id: newId('ch'), type: kind, source: { sheetId: sheet.id, range: rg }, x: 0, y: 0, w: kind === 'kpi' ? 300 : 520, h: tall, seriesInRows: summarize || DISTRIBUTION.has(kind) ? undefined : defaultSeriesInRows(rg),
    summarize,   // its title follows the fields until one is typed in
    dataLabels: summarize && !DISTRIBUTION.has(kind) ? true : kind === 'waterfall' || kind === 'funnel' || kind === 'treemap' || kind === 'heatmap' ? true : undefined,
  };
  place(chart);
}

// ── on-sheet layer ────────────────────────────────────────────────────────

interface LayerProps { sheet: Sheet; zoom: number; panes: ObjPane[] }

export function SheetChartLayer({ sheet, zoom, panes }: LayerProps) {
  const [selected, setSelected] = useState<string | null>(null);
  const [editing, setEditing] = useState<string | null>(null);
  useEffect(() => {
    const h = (e: Event) => setSelected((e as CustomEvent<string>).detail);
    const ed = (e: Event) => { const id = (e as CustomEvent<string>).detail; setSelected(id); setEditing(id); };
    window.addEventListener('meebi:chart-selected', h);
    window.addEventListener('meebi:chart-edit', ed);
    return () => { window.removeEventListener('meebi:chart-selected', h); window.removeEventListener('meebi:chart-edit', ed); };
  }, []);
  // clicking the grid deselects
  useEffect(() => {
    if (!selected) return;
    const h = (e: PointerEvent) => { if (!(e.target as HTMLElement).closest('[data-sheet-chart], [role="dialog"], [role="menu"]')) setSelected(null); };
    window.addEventListener('pointerdown', h, true);
    return () => window.removeEventListener('pointerdown', h, true);
  }, [selected]);
  const charts = sheet.charts ?? [];
  if (!charts.length) return null;
  const editChart = charts.find(c => c.id === editing);
  return (
    <>
      {panes.map(p => (
        <div key={p.key} className="pointer-events-none absolute z-[10] overflow-hidden" style={{ left: p.left, top: p.top, width: p.width, height: p.height }}>
          {charts.map(ch => {
            // always kept in the scrolling pane (so a drag never loses it); in a frozen pane only while some of it shows there
            const shown = panesFor(panes, { x: ch.x * zoom, y: ch.y * zoom, w: ch.w * zoom, h: ch.h * zoom });
            if (p.key !== 'main' && !shown.includes(p)) return null;
            return (
              <ChartBox key={ch.id} ch={ch} sheetId={sheet.id} zoom={zoom} pane={p} primary={(shown[0] ?? panes[0]) === p} selected={selected === ch.id}
                onSelect={() => setSelected(ch.id)} onEdit={() => setEditing(ch.id)} />
            );
          })}
        </div>
      ))}
      {editChart && <ChartDialog sheetId={sheet.id} chart={editChart} onClose={() => setEditing(null)} />}
    </>
  );
}

function ChartBox({ ch, sheetId, zoom, pane, primary, selected, onSelect, onEdit }: { ch: SheetChart; sheetId: string; zoom: number; pane: ObjPane; primary: boolean; selected: boolean; onSelect: () => void; onEdit: () => void }) {
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  const gen = useStore(s => s.gen);
  const [draft, setDraft] = useState<{ x: number; y: number; w: number; h: number } | null>(null);
  const drag = useRef<{ mode: 'move' | 'size'; sx: number; sy: number; orig: { x: number; y: number; w: number; h: number } } | null>(null);
  const boxRef = useRef<HTMLDivElement>(null);
  const data = useMemo(() => dataForChart(readerFor(wb, engine, ch.source.sheetId), ch), [wb, engine, gen, ch.source, ch.seriesInRows, ch.summarize, ch.type, ch.bins, ch.series]); // eslint-disable-line react-hooks/exhaustive-deps
  const cfg = useMemo(() => chartConfig(ch, data), [ch, data]);
  const g = draft ?? ch;
  const pos = { left: g.x * zoom - pane.dx, top: g.y * zoom - pane.dy, width: g.w * zoom, height: g.h * zoom };
  const update = (patch: Partial<SheetChart>, label: string) => useStore.getState().updateSheet(sheetId, s => ({ ...s, charts: (s.charts ?? []).map(c => (c.id === ch.id ? { ...c, ...patch } : c)) }), label);
  const remove = () => useStore.getState().updateSheet(sheetId, s => ({ ...s, charts: (s.charts ?? []).filter(c => c.id !== ch.id) }), 'Delete chart');

  const onPointerDown = (e: React.PointerEvent, mode: 'move' | 'size') => {
    if (e.button !== 0) return;
    e.stopPropagation();
    if (!selected) { onSelect(); boxRef.current?.focus({ preventScroll: true }); if (e.pointerType === 'touch' && mode === 'move') return; }
    boxRef.current?.focus({ preventScroll: true });
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    drag.current = { mode, sx: e.clientX, sy: e.clientY, orig: { x: ch.x, y: ch.y, w: ch.w, h: ch.h } };
  };
  const onPointerMove = (e: React.PointerEvent) => {
    const d = drag.current; if (!d) return;
    const dx = (e.clientX - d.sx) / zoom, dy = (e.clientY - d.sy) / zoom;
    setDraft(d.mode === 'move' ? { ...d.orig, x: Math.max(0, d.orig.x + dx), y: Math.max(0, d.orig.y + dy) } : { ...d.orig, w: Math.max(160, d.orig.w + dx), h: Math.max(120, d.orig.h + dy) });
  };
  const onPointerUp = () => {
    const d = drag.current; drag.current = null;
    if (d && draft && (draft.x !== ch.x || draft.y !== ch.y || draft.w !== ch.w || draft.h !== ch.h)) update(draft, d.mode === 'move' ? 'Move chart' : 'Resize chart');
    setDraft(null);
  };
  const nudge = (dx: number, dy: number) => update({ x: Math.max(0, ch.x + dx), y: Math.max(0, ch.y + dy) }, 'Move chart');

  return (
    <div ref={boxRef} data-sheet-chart tabIndex={0} role="figure" aria-label={ch.alt || ch.title || 'Chart'}
      className={cx('pointer-events-auto absolute flex flex-col rounded-md border bg-white shadow-sm outline-none', selected ? 'border-blue-500 ring-2 ring-blue-500/30' : 'border-slate-300')}
      style={{ ...pos, touchAction: selected ? 'none' : 'auto', cursor: selected ? 'move' : 'default' }}
      onMouseDown={e => e.stopPropagation()} onTouchStart={e => e.stopPropagation()} onTouchEnd={e => e.stopPropagation()} onContextMenu={e => e.stopPropagation()}
      onDoubleClick={e => { e.stopPropagation(); onEdit(); }}
      onPointerDown={e => onPointerDown(e, 'move')} onPointerMove={onPointerMove} onPointerUp={onPointerUp} onPointerCancel={onPointerUp}
      onKeyDown={e => {
        e.stopPropagation();
        if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); remove(); window.dispatchEvent(new Event('meebi:focus-grid')); }
        else if (e.key === 'Escape') window.dispatchEvent(new Event('meebi:focus-grid'));
        else if (e.key === 'Enter' || e.key === 'F2') onEdit();
        else if (e.key.startsWith('Arrow')) { e.preventDefault(); const st = e.shiftKey ? 1 : 10; nudge(e.key === 'ArrowLeft' ? -st : e.key === 'ArrowRight' ? st : 0, e.key === 'ArrowUp' ? -st : e.key === 'ArrowDown' ? st : 0); }
        else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); if (e.shiftKey) useStore.getState().redo(); else useStore.getState().undo(); }
      }}>
      {(ch.title || ch.summarize) && <div className="shrink-0 truncate px-3 pt-2 text-center font-semibold text-slate-800" style={{ fontSize: Math.max(11, 14 * zoom) }}>{ch.title ?? chartHeading(readerFor(wb, engine, ch.source.sheetId), ch)}</div>}
      <div className="min-h-0 flex-1 p-2">
        {ch.blank ? (
          <div className="flex h-full flex-col items-center justify-center gap-2 text-center text-xs text-slate-500">
            <BarChart3 className="h-8 w-8 text-slate-300" />
            <span>Empty chart. Choose what to show.</span>
            <button type="button" className="pointer-events-auto rounded-md border border-blue-600 px-2.5 py-1 font-medium text-blue-700 hover:bg-blue-50" onPointerDown={e => e.stopPropagation()} onClick={onEdit}>Choose data</button>
          </div>
        ) : data.series.length ? <Chart key={ch.type} type={cfg.type} data={cfg.data} options={cfg.options} /> : <div className="flex h-full items-center justify-center text-xs text-slate-400">No numbers in {rangeToA1(ch.source.range)}</div>}
      </div>
      {selected && primary && (
        <>
          <div className="absolute z-[1] flex gap-1 rounded-md border border-slate-200 bg-white p-0.5 shadow" style={{ top: toolbarTop(pane, pos.top, pos.height), right: toolbarRight(pane, pos.left, pos.width) }} onPointerDown={e => e.stopPropagation()}>
            {ch.summarize && (
              <select aria-label="Summarize by" title="How to summarize each value" className="h-7 rounded border-0 bg-slate-50 px-1 text-xs text-slate-700 hover:bg-slate-100"
                value={ch.summarize.fn + (ch.summarize.value !== undefined ? `:${ch.summarize.value}` : '')}
                onChange={e => { const [fn, v] = e.target.value.split(':'); update({ summarize: { ...ch.summarize!, fn: fn as SummarizeFn, value: v === undefined ? undefined : +v }, title: undefined }, 'Change summary'); }}>
                <option value="count">Count of rows</option>
                {(() => {
                  const rd = readerFor(wb, engine, ch.source.sheetId), isNum = numericColumns(rd, ch.source.range);
                  return rangeHeaders(rd, ch.source.range).map((h, i) => i === ch.summarize!.by ? null : (isNum[i] ? ['sum', 'avg', 'min', 'max', 'countDistinct'] as SummarizeFn[] : ['countDistinct'] as SummarizeFn[]).map(fn => <option key={fn + i} value={`${fn}:${i}`}>{SUMMARIZE_LABEL[fn]} of {h}</option>));
                })()}
              </select>
            )}
            <button type="button" title="Edit chart (Enter)" className="rounded p-1.5 text-slate-600 hover:bg-slate-100" onClick={onEdit}><Pencil className="h-3.5 w-3.5" /></button>
            <button type="button" title="Delete chart (Del)" className="rounded p-1.5 text-slate-600 hover:bg-red-50 hover:text-red-600" onClick={remove}><Trash2 className="h-3.5 w-3.5" /></button>
          </div>
          <div title="Drag to resize" className="absolute -bottom-1.5 -right-1.5 h-4 w-4 cursor-nwse-resize rounded-full border-2 border-blue-600 bg-white" style={{ touchAction: 'none' }}
            onPointerDown={e => onPointerDown(e, 'size')} onPointerMove={onPointerMove} onPointerUp={onPointerUp} />
        </>
      )}
    </div>
  );
}

const PIE_LIKE = new Set<SheetChartType>(['pie', 'donut', 'halfDonut', 'polarArea']);

function ChartDialog({ sheetId, chart, onClose }: { sheetId: string; chart: SheetChart; onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const src = wb.sheets.find(s => s.id === chart.source.sheetId);
  const [type, setType] = useState(chart.type);
  const [family, setFamily] = useState(CHART_TYPES.find(k => k.type === chart.type)?.family ?? 'Column');
  const [title, setTitle] = useState(chart.title ?? '');
  const [ref, setRef] = useState(`${src && src.id !== sheetId ? `'${src.name}'!` : ''}${rangeToA1(chart.source.range)}`);
  const [rowsSeries, setRowsSeries] = useState(!!chart.seriesInRows);
  const [legend, setLegend] = useState(chart.legend ?? 'auto');
  const [labels, setLabels] = useState(!!chart.dataLabels);
  const [trend, setTrend] = useState(!!chart.trendline);
  const [palette, setPalette] = useState(chart.palette ?? 0);
  const [xTitle, setXTitle] = useState(chart.xTitle ?? '');
  const [yTitle, setYTitle] = useState(chart.yTitle ?? '');
  const [grid, setGrid] = useState(!chart.noGridlines);
  const [bins, setBins] = useState(chart.bins ? String(chart.bins) : '');
  const [max, setMax] = useState(chart.max !== undefined ? String(chart.max) : '');
  const [target, setTarget] = useState(chart.target !== undefined ? String(chart.target) : '');
  const engine = useStore(s => s.engine);
  // what to show: the X axis (a column, or the cells as laid out) and one or more Y values
  const TABLE = -2, NONE = -1, NOGROUP = -3;
  const sm = chart.summarize;
  const [xBy, setXBy] = useState<number>(sm ? (chart.type === 'boxWhisker' && sm.by === sm.value ? NOGROUP : sm.by) : chart.blank ? NONE : TABLE);
  const [measures, setMeasures] = useState<ChartMeasure[]>(sm ? [{ value: sm.value, fn: sm.fn }, ...(sm.extra ?? [])] : [{ fn: 'count' }]);
  const [split, setSplit] = useState<number | undefined>(sm?.split);
  const [order, setOrder] = useState<NonNullable<ChartSummary['sort']>>(sm?.sort ?? 'value');
  const source = useMemo(() => {
    const bang = ref.lastIndexOf('!');
    const sh = bang > 0 ? wb.sheets.find(x => x.name.toLowerCase() === ref.slice(0, bang).replace(/^'|'$/g, '').toLowerCase()) : wb.sheets.find(x => x.id === sheetId);
    const rg = parseRange(bang > 0 ? ref.slice(bang + 1) : ref);
    if (!sh || !rg) return { headers: [] as string[], numeric: [] as boolean[] };
    const rd = readerFor(wb, engine, sh.id);
    return { headers: rangeHeaders(rd, rg), numeric: numericColumns(rd, rg) };
  }, [wb, engine, ref, sheetId]);
  const headers = source.headers;
  const [err, setErr] = useState('');
  const setMeasure = (i: number, m: ChartMeasure) => { setMeasures(ms => ms.map((x, j) => (j === i ? m : x))); setErr(''); };
  const oneValue = ONE_VALUE.has(type);
  const nested = NESTED.has(type);
  const pickType = (t: SheetChartType) => {
    setType(t); setErr('');
    if (ONE_VALUE.has(t)) { setMeasures(ms => ms.slice(0, 1)); setSplit(undefined); }
    if (t === 'boxWhisker') {
      // a box needs numbers: keep a numeric Y column, or take the first one
      setMeasures(ms => { const v = ms[0]?.value !== undefined && source.numeric[ms[0].value] ? ms[0].value : source.numeric.findIndex(Boolean); return [{ fn: 'avg', value: v >= 0 ? v : undefined }]; });
      if (xBy === NONE || xBy === TABLE) setXBy(NOGROUP);
    } else if (xBy === NOGROUP) setXBy(NONE);
    if (t === 'histogram' && xBy >= 0 && !source.numeric[xBy]) { const n = source.numeric.findIndex(Boolean); setXBy(n >= 0 ? n : NONE); }
  };
  const save = () => {
    const bang = ref.lastIndexOf('!');
    let srcId = chart.source.sheetId;
    if (bang > 0) {
      const name = ref.slice(0, bang).replace(/^'|'$/g, '').toLowerCase();
      const sh = wb.sheets.find(s => s.name.toLowerCase() === name);
      if (!sh) { setErr(`There's no sheet called ${ref.slice(0, bang)}.`); return; }
      srcId = sh.id;
    } else srcId = sheetId;
    const rg = parseRange(bang > 0 ? ref.slice(bang + 1) : ref);
    if (!rg) { setErr('Type a range like A1:D12 or Sheet2!A1:B20.'); return; }
    let summarize: ChartSummary | undefined;
    if (type === 'boxWhisker') {
      const v = measures[0]?.value;
      if (xBy === TABLE) summarize = undefined;
      else if (v === undefined) { setErr('Pick the column of numbers for the boxes.'); return; }
      else summarize = { by: xBy >= 0 ? xBy : v, value: v, fn: 'avg' };
    } else if (type === 'histogram') {
      if (xBy === NONE) { setErr('Pick the column of numbers to group into ranges.'); return; }
      summarize = xBy >= 0 ? { by: xBy, fn: 'count' } : undefined;
    } else {
      if (xBy === NONE) { setErr(`Pick what goes ${PIE_LIKE.has(type) ? 'in the slices' : nested ? 'in the groups' : 'along the X axis'}.`); return; }
      const bad = measures.find(m => m.fn !== 'count' && m.value === undefined);
      if (xBy >= 0 && bad) { setErr(`Pick the column to ${SUMMARIZE_LABEL[bad.fn].toLowerCase()} for the values.`); return; }
      const [first, ...rest] = oneValue ? measures.slice(0, 1) : measures;
      const sp = oneValue ? undefined : split;
      summarize = xBy >= 0 ? { by: xBy, value: first.value, fn: first.fn, extra: sp === undefined && rest.length ? rest : undefined, split: sp, sort: order === 'value' ? undefined : order } : undefined;
    }
    const num = (x: string) => (x.trim() !== '' && isFinite(+x) ? +x : undefined);
    useStore.getState().updateSheet(sheetId, s => ({
      ...s, charts: (s.charts ?? []).map(c => (c.id === chart.id ? {
        ...c, type, title: title.trim() || undefined, source: { sheetId: srcId, range: rg }, seriesInRows: rowsSeries,
        legend: legend === 'auto' ? undefined : (legend as SheetChart['legend']), dataLabels: labels || undefined, trendline: trend || undefined,
        palette: palette || undefined, xTitle: xTitle.trim() || undefined, yTitle: yTitle.trim() || undefined, noGridlines: grid ? undefined : true,
        bins: type === 'histogram' ? num(bins) : undefined, max: type === 'gauge' ? num(max) : undefined, target: type === 'gauge' ? num(target) : undefined,
        summarize, blank: undefined,
        // series read from an Excel file keep their own cells until the chart's range or layout is changed
        series: c.series && !summarize && srcId === c.source.sheetId && rowsSeries === !!c.seriesInRows && rg.r1 === c.source.range.r1 && rg.c1 === c.source.range.c1 && rg.r2 === c.source.range.r2 && rg.c2 === c.source.range.c2 ? c.series : undefined,
      } : c)),
    }), 'Edit chart');
    onClose();
  };
  const cols = headers.map((h, i) => ({ value: String(i), label: h }));
  const numCols = cols.filter(o => source.numeric[+o.value]);
  const ofOptions = (fn: SummarizeFn) => fn === 'count' ? [{ value: '', label: 'Rows' }, ...cols] : fn === 'countDistinct' ? cols : numCols;
  const kinds = CHART_TYPES.filter(k => k.family === family);
  const hint = CHART_TYPES.find(k => k.type === type)?.hint;
  const xLabel = PIE_LIKE.has(type) || type === 'sunburst' ? (type === 'sunburst' ? 'Inner ring (groups)' : 'Slices (categories)') : type === 'treemap' ? 'Groups (rectangles)' : type === 'heatmap' ? 'Rows' : type === 'funnel' ? 'Stages' : type === 'waterfall' ? 'Steps' : type === 'radar' || type === 'filledRadar' ? 'Spokes (categories)' : 'X axis (categories)';
  const splitLabel = type === 'sunburst' ? 'Outer ring (sub-groups)' : type === 'treemap' ? 'Sub-groups inside each rectangle' : type === 'heatmap' ? 'Columns' : 'Split into series by (legend)';
  const showTrend = ['column', 'bar', 'line', 'lineMarkers', 'smoothLine', 'stepLine', 'area', 'combo', 'comboArea'].includes(type);
  const showAxes = !PIE_LIKE.has(type) && !['sunburst', 'treemap', 'heatmap', 'gauge', 'kpi', 'radar', 'filledRadar'].includes(type);
  return (
    <Modal title={<span className="flex items-center gap-2"><BarChart3 className="h-4 w-4 text-blue-600" />Chart</span>} onClose={onClose} width={780}
      footer={<>{err && <span className="mr-auto text-xs text-red-600">{err}</span>}<Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={save}>Apply</Btn></>}>
      <div className="space-y-3">
        <Field group label="Chart type">
          <div className="grid gap-2 sm:grid-cols-[11rem_minmax(0,1fr)]">
            <div className="flex gap-1 overflow-x-auto sm:flex-col sm:overflow-visible" role="tablist" aria-label="Chart families">
              {CHART_FAMILIES.map(f => (
                <button type="button" role="tab" aria-selected={family === f.family} key={f.family} onClick={() => setFamily(f.family)}
                  className={cx('shrink-0 whitespace-nowrap rounded-md px-2 py-1 text-left text-xs', family === f.family ? 'bg-blue-50 font-semibold text-blue-800' : 'text-slate-600 hover:bg-slate-100', CHART_TYPES.some(k => k.family === f.family && k.type === type) && family !== f.family && 'text-blue-700')}>{f.label}</button>
              ))}
            </div>
            <div>
              <div className="grid grid-cols-2 gap-1.5 sm:grid-cols-3">
                {kinds.map(k => (
                  <button type="button" key={k.type} onClick={() => pickType(k.type)} title={k.hint} aria-pressed={type === k.type}
                    className={cx('flex items-center gap-2 rounded-md border px-2 py-1.5 text-left text-xs', type === k.type ? 'border-blue-600 bg-blue-50 font-medium text-blue-800' : 'border-slate-200 text-slate-700 hover:bg-slate-50')}>
                    <ChartThumb type={k.type} className="h-7 w-10 shrink-0" />{k.label}
                  </button>
                ))}
              </div>
              {hint && <p className="mt-1.5 text-xs text-slate-500">{CHART_LABEL[type]}: {hint}.</p>}
            </div>
          </div>
        </Field>

        <div className="space-y-3 rounded-lg border border-slate-200 bg-slate-50/60 p-3">
          <div className="text-xs font-semibold uppercase tracking-wide text-slate-500">What to show</div>
          {type === 'histogram' ? (
            <div className="grid gap-2 sm:grid-cols-[minmax(0,1fr)_9rem]">
              <Field label="Numbers to group into ranges">
                <Select aria-label="Histogram column" value={String(xBy)} onChange={v => { setXBy(+v); setErr(''); }}
                  options={[...(xBy === NONE ? [{ value: String(NONE), label: 'Choose a column…' }] : []), ...numCols, { value: String(TABLE), label: 'Use the cells as laid out' }]} />
              </Field>
              <Field label="Number of bins"><TextInput type="number" min={1} max={60} value={bins} placeholder="Automatic" onChange={e => setBins(e.target.value)} /></Field>
            </div>
          ) : type === 'boxWhisker' ? (
            <div className="grid gap-2 sm:grid-cols-2">
              <Field label="Numbers">
                <Select aria-label="Box values" value={measures[0]?.value === undefined ? '' : String(measures[0].value)} onChange={v => setMeasure(0, { fn: 'avg', value: v === '' ? undefined : +v })}
                  options={[...(measures[0]?.value === undefined ? [{ value: '', label: 'Choose a column…' }] : []), ...numCols]} />
              </Field>
              <Field label="One box per">
                <Select aria-label="Box groups" value={String(xBy < 0 && xBy !== TABLE ? NOGROUP : xBy)} onChange={v => { setXBy(+v); setErr(''); }}
                  options={[{ value: String(NOGROUP), label: 'One box for all the numbers' }, ...cols.filter(o => +o.value !== measures[0]?.value), { value: String(TABLE), label: 'Each column as laid out' }]} />
              </Field>
            </div>
          ) : (
            <>
              <Field label={xLabel}>
                <Select aria-label="X axis" value={String(xBy)} onChange={v => { setXBy(+v); setErr(''); if (+v === split) setSplit(undefined); }}
                  options={[...(xBy === NONE || xBy === NOGROUP ? [{ value: String(NONE), label: 'Choose a column…' }] : []), ...cols, { value: String(TABLE), label: 'Use the cells as laid out (no grouping)' }]} />
              </Field>
              {xBy !== TABLE ? (
                <>
                  <Field group label={PIE_LIKE.has(type) ? 'Size of each slice' : type === 'heatmap' ? 'Colour by' : type === 'gauge' || type === 'kpi' ? 'Number to show (added up)' : 'Values'}>
                    <div className="space-y-1.5">
                      {measures.map((m, i) => (
                        <div key={i} className="grid grid-cols-[9rem_auto_minmax(0,1fr)_1.75rem] items-center gap-2">
                          <Select aria-label={`Y value ${i + 1} calculation`} value={m.fn}
                            onChange={v => { const fn = v as SummarizeFn; const ok = ofOptions(fn).some(o => o.value === (m.value === undefined ? '' : String(m.value))); setMeasure(i, { fn, value: ok ? m.value : fn === 'count' ? undefined : (ofOptions(fn)[0] ? +ofOptions(fn)[0].value : undefined) }); }}
                            options={(Object.keys(SUMMARIZE_LABEL) as SummarizeFn[]).map(f => ({ value: f, label: SUMMARIZE_LABEL[f] }))} />
                          <span className="text-xs text-slate-500">of</span>
                          <Select aria-label={`Y value ${i + 1} column`} value={m.value === undefined ? '' : String(m.value)}
                            onChange={v => setMeasure(i, { ...m, value: v === '' ? undefined : +v, fn: m.fn === 'count' && v !== '' && source.numeric[+v] ? 'sum' : m.fn })}
                            options={[...(m.fn !== 'count' && m.value === undefined ? [{ value: '', label: 'Choose a column…' }] : []), ...ofOptions(m.fn)]} />
                          {measures.length > 1 ? <button type="button" title="Remove this value" className="rounded p-1 text-slate-500 hover:bg-red-50 hover:text-red-600" onClick={() => setMeasures(ms => ms.filter((_, j) => j !== i))}><Trash2 className="h-3.5 w-3.5" /></button> : <span />}
                        </div>
                      ))}
                      {split === undefined && !oneValue && !nested && <button type="button" className="text-xs font-medium text-blue-700 hover:underline" onClick={() => setMeasures(ms => [...ms, { fn: 'sum', value: source.numeric.findIndex((n, j) => n && j !== xBy) >= 0 ? source.numeric.findIndex((n, j) => n && j !== xBy) : undefined }])}>+ Add another value</button>}
                      {(type === 'scatter' || type === 'scatterLines' || type === 'bubble') && <p className="text-xs text-slate-500">The first value is X, the second is Y{type === 'bubble' ? ', the third sets the bubble size' : ''}. Each {headers[xBy] ?? 'category'} is one point.</p>}
                    </div>
                  </Field>
                  <div className="grid gap-2 sm:grid-cols-2">
                    {!oneValue && (
                      <Field label={splitLabel}>
                        <Select aria-label="Split by" value={split === undefined ? '' : String(split)} onChange={v => { setSplit(v === '' ? undefined : +v); if (v !== '') setMeasures(ms => ms.slice(0, 1)); }}
                          options={[{ value: '', label: 'None' }, ...cols.filter(o => +o.value !== xBy)]} />
                      </Field>
                    )}
                    <Field label="Order">
                      <Select aria-label="Order" value={order} onChange={v => setOrder(v as typeof order)}
                        options={[{ value: 'value', label: 'Biggest first' }, { value: 'label', label: 'A to Z / oldest first' }, { value: 'none', label: 'As in the sheet' }]} />
                    </Field>
                  </div>
                </>
              ) : (
                <>
                  <Checkbox checked={rowsSeries} onChange={setRowsSeries} label="Series in rows (switch row/column)" />
                  {type === 'stock' && <p className="text-xs text-slate-500">Lay the columns out as Date, High, Low, Close (or Date, Open, High, Low, Close).</p>}
                </>
              )}
            </>
          )}
        </div>

        <Field label="Data range" hint="The cells the columns above come from. Headings in the first row name them.">
          <TextInput value={ref} onChange={e => { setRef(e.target.value); setErr(''); }} className="font-mono" />
        </Field>

        <div className="space-y-3 rounded-lg border border-slate-200 p-3">
          <div className="text-xs font-semibold uppercase tracking-wide text-slate-500">Format</div>
          <Field label="Chart title"><TextInput value={title} onChange={e => setTitle(e.target.value)} placeholder="Automatic" /></Field>
          <Field group label="Colours">
            <div className="flex flex-wrap gap-1.5">
              {CHART_PALETTES.map((p, i) => (
                <button type="button" key={p.name} title={p.name} aria-pressed={palette === i} onClick={() => setPalette(i)}
                  className={cx('flex items-center gap-0.5 rounded-md border px-1.5 py-1', palette === i ? 'border-blue-600 ring-2 ring-blue-500/30' : 'border-slate-200 hover:bg-slate-50')}>
                  {p.colors.slice(0, 6).map(c => <span key={c} className="block h-3 w-2.5 rounded-sm" style={{ background: c }} />)}
                  <span className="ml-1 text-[11px] text-slate-600">{p.name}</span>
                </button>
              ))}
            </div>
          </Field>
          {showAxes && (
            <div className="grid gap-2 sm:grid-cols-2">
              <Field label="Category axis title"><TextInput value={xTitle} onChange={e => setXTitle(e.target.value)} placeholder="None" /></Field>
              <Field label="Value axis title"><TextInput value={yTitle} onChange={e => setYTitle(e.target.value)} placeholder="None" /></Field>
            </div>
          )}
          {type === 'gauge' && (
            <div className="grid gap-2 sm:grid-cols-2">
              <Field label="Maximum"><TextInput type="number" value={max} placeholder="Automatic" onChange={e => setMax(e.target.value)} /></Field>
              <Field label="Target (needle)"><TextInput type="number" value={target} placeholder="None" onChange={e => setTarget(e.target.value)} /></Field>
            </div>
          )}
          <div className="grid gap-2 sm:grid-cols-2">
            <Field label="Legend"><Select value={legend} onChange={v => setLegend(v as typeof legend)} options={[{ value: 'auto', label: 'Automatic' }, { value: 'top', label: 'Top' }, { value: 'bottom', label: 'Bottom' }, { value: 'right', label: 'Right' }, { value: 'none', label: 'None' }]} /></Field>
            <div className="flex flex-col justify-end gap-1.5 pb-1">
              <Checkbox checked={labels} onChange={setLabels} label="Data labels" />
              {showAxes && <Checkbox checked={grid} onChange={setGrid} label="Gridlines" />}
              {showTrend && <Checkbox checked={trend} onChange={setTrend} label="Linear trendline" />}
            </div>
          </div>
        </div>
      </div>
    </Modal>
  );
}
