// Excel-style charts that float over the cells of a sheet. Each chart reads
// a cell range, redraws when the cells change, and can be moved, resized,
// edited (type, title, range, legend, labels, trendline) and deleted.

import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Chart as ChartJS, BarController, LineController, DoughnutController, ScatterController, CategoryScale, LinearScale,
  BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler, Title, type ChartConfiguration, type ChartType,
} from 'chart.js';
import { Chart } from 'react-chartjs-2';
import { Pencil, Trash2, BarChart3 } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Sheet, SheetChart, SheetChartType, Range, Workbook, SummarizeFn } from '../../engine/types';
import type { CalcEngine } from '../../engine/calc';
import { chartData, defaultSeriesInRows, recommendChart, tightRange, suggestSummary, summarizeData, dataForChart, rangeHeaders, numericColumns, SUMMARIZE_LABEL, type CellReader, type SheetChartData } from '../../engine/sheetChart';
import { getStyle, currentRegion, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, addSheet, usedExtent } from '../../engine/workbook';
import { formatValue, isDateFormat } from '../../engine/format';
import { newId, rangeToA1, parseRange } from '../../engine/address';
import { PALETTE } from '../report/visualData';
import { Modal, Btn, Select, TextInput, Field, Checkbox, cx } from '../common';

ChartJS.register(BarController, LineController, DoughnutController, ScatterController, CategoryScale, LinearScale, BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler, Title);

export const CHART_TYPES: { type: SheetChartType; label: string }[] = [
  { type: 'column', label: 'Clustered column' },
  { type: 'stackedColumn', label: 'Stacked column' },
  { type: 'bar', label: 'Clustered bar' },
  { type: 'stackedBar', label: 'Stacked bar' },
  { type: 'line', label: 'Line' },
  { type: 'area', label: 'Area' },
  { type: 'combo', label: 'Column + line' },
  { type: 'pie', label: 'Pie' },
  { type: 'donut', label: 'Doughnut' },
  { type: 'scatter', label: 'Scatter (XY)' },
];

export function readerFor(wb: Workbook, engine: CalcEngine, sheetId: string): CellReader {
  const sheet = wb.sheets.find(s => s.id === sheetId);
  return {
    value: (r, c) => engine.getValue(sheetId, r, c),
    text: (r, c) => { const v = engine.getValue(sheetId, r, c); return sheet ? formatValue(v, getStyle(sheet, r, c)?.nf).text : String(v ?? ''); },
    isDate: (r, c) => typeof engine.getValue(sheetId, r, c) === 'number' && !!sheet && isDateFormat(getStyle(sheet, r, c)?.nf),
  };
}

const alpha = (hex: string, a: number) => hex + Math.round(a * 255).toString(16).padStart(2, '0');
const compact = (v: number) => formatValue(v, Math.abs(v) >= 1e6 ? '#,##0.0,,"M"' : Math.abs(v) >= 1e4 ? '#,##0.0,"K"' : '#,##0.##').text;

function linearTrend(values: (number | null)[]): (number | null)[] {
  const pts = values.map((v, i) => [i, v] as const).filter((p): p is readonly [number, number] => p[1] !== null);
  if (pts.length < 2) return values.map(() => null);
  const n = pts.length, sx = pts.reduce((a, p) => a + p[0], 0), sy = pts.reduce((a, p) => a + p[1], 0);
  const sxy = pts.reduce((a, p) => a + p[0] * p[1], 0), sxx = pts.reduce((a, p) => a + p[0] * p[0], 0);
  const b = (n * sxy - sx * sy) / (n * sxx - sx * sx || 1), a = (sy - b * sx) / n;
  return values.map((_, i) => a + b * i);
}

/** Chart.js configuration for a sheet chart (used on screen and for xlsx export images). */
export function chartConfig(ch: SheetChart, d: SheetChartData, forExport = false): ChartConfiguration {
  const t = ch.type;
  const round = t === 'pie' || t === 'donut';
  const horizontal = t === 'bar' || t === 'stackedBar';
  const stacked = t === 'stackedColumn' || t === 'stackedBar';
  const legendPos = ch.legend ?? (round || d.series.length > 1 ? (round ? 'right' : 'bottom') : 'none');
  let type: ChartType = 'bar';
  let datasets: ChartConfiguration['data']['datasets'];
  if (round) {
    type = 'doughnut';
    const s = d.series[0] ?? { name: '', values: [] };
    datasets = [{ label: s.name, data: s.values.map(v => v ?? 0), backgroundColor: d.categories.map((_, i) => PALETTE[i % PALETTE.length]), borderColor: '#fff', borderWidth: 2 }];
  } else if (t === 'scatter') {
    type = 'scatter';
    // first series is X, the rest are Y
    const xs = d.series[0]?.values ?? [];
    datasets = (d.series.length > 1 ? d.series.slice(1) : d.series).map((s, i) => ({
      label: s.name, data: s.values.map((y, j) => ({ x: d.series.length > 1 ? xs[j] ?? 0 : j + 1, y: y ?? NaN })),
      backgroundColor: PALETTE[i % PALETTE.length], borderColor: PALETTE[i % PALETTE.length], pointRadius: 4,
    }));
  } else {
    type = t === 'line' || t === 'area' ? 'line' : 'bar';
    datasets = d.series.map((s, i) => {
      const color = PALETTE[i % PALETTE.length];
      const asLine = t === 'line' || t === 'area' || (t === 'combo' && i > 0);
      return {
        type: asLine ? 'line' : 'bar', label: s.name, data: s.values,
        backgroundColor: t === 'area' ? alpha(color, 0.18) : color, borderColor: color,
        borderWidth: asLine ? 2 : 0, fill: t === 'area', tension: 0, pointRadius: d.categories.length > 40 ? 0 : 2.5,
        borderRadius: asLine ? 0 : 3, maxBarThickness: 48, order: asLine ? 0 : 1,
      } as never;
    });
    if (ch.trendline && d.series[0]) {
      datasets.push({ type: 'line', label: `Trend (${d.series[0].name})`, data: linearTrend(d.series[0].values), borderColor: '#475569', borderDash: [6, 4], borderWidth: 1.5, pointRadius: 0, fill: false, _noLabels: true, order: -1 } as never);
    }
  }
  const axis = (grid: boolean) => ({ stacked, ...(grid && ch.dataLabels ? { grace: '8%' } : {}), grid: { display: grid, color: '#eef1f5' }, border: { display: false }, ticks: { color: '#64748b', font: { size: 11 }, ...(grid ? { callback: (v: string | number) => compact(+v) } : {}) } });
  return {
    type,
    data: { labels: t === 'scatter' ? undefined : d.categories, datasets },
    options: {
      responsive: !forExport, maintainAspectRatio: false, animation: false,
      indexAxis: horizontal ? 'y' : 'x',
      layout: { padding: { right: ch.dataLabels && horizontal ? 36 : 8, top: ch.dataLabels ? 14 : 4 } },
      cutout: t === 'donut' ? '55%' : t === 'pie' ? 0 : undefined,
      plugins: {
        legend: { display: legendPos !== 'none', position: legendPos === 'none' ? 'bottom' : legendPos, labels: { boxWidth: 10, boxHeight: 10, font: { size: 11 }, color: '#334155' } },
        tooltip: { enabled: !forExport },
        meebiLabels: { enabled: !!ch.dataLabels, fmt: compact },
      },
      scales: round ? {} : horizontal ? { x: axis(true), y: axis(false) } : { x: axis(t === 'scatter'), y: axis(true) },
    } as never,
  };
}

/** Render a chart to a PNG data URL (for xlsx export). */
export function chartToPng(ch: SheetChart, d: SheetChartData, width: number, height: number): string {
  const canvas = document.createElement('canvas');
  canvas.width = width * 2; canvas.height = height * 2;
  const cfg = chartConfig(ch, d, true);
  const plugins = [{ id: 'bg', beforeDraw: (c: ChartJS) => { c.ctx.save(); c.ctx.fillStyle = '#fff'; c.ctx.fillRect(0, 0, c.width, c.height); c.ctx.restore(); } }];
  if (ch.title) (cfg.options as Record<string, unknown>).plugins = { ...(cfg.options!.plugins as object), title: { display: true, text: ch.title, font: { size: 14, weight: 'bold' }, color: '#0f172a' } };
  (cfg.options as Record<string, unknown>).devicePixelRatio = 2;
  const chart = new ChartJS(canvas, { ...cfg, plugins } as ChartConfiguration);
  const url = canvas.toDataURL('image/png');
  chart.destroy();
  return url;
}

/** The visible part of the sheet (unzoomed content pixels), kept up to date by the grid. */
export const gridViewport = { x: 0, y: 0, w: 1000, h: 600 };

/** Where a new chart goes: to the right of the data like Excel, or into view when that spot is off-screen. */
function placeNear(sheet: Sheet, rg: Range, w: number, h: number) {
  let x = 0, y = 0;
  for (let c = 0; c <= rg.c2; c++) if (!sheet.hiddenCols[c]) x += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
  for (let r = 0; r < rg.r1; r++) if (!sheet.hiddenRows[r]) y += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  const vp = gridViewport;
  let px = x + 24, py = y + 8;
  const size = { w: Math.min(w, Math.max(200, vp.w - 32)), h: Math.min(h, Math.max(160, vp.h - 32)) };
  if (px + size.w > vp.x + vp.w || px < vp.x) px = vp.x + Math.max(8, (vp.w - size.w) / 2);
  if (py + 40 > vp.y + vp.h || py < vp.y) py = vp.y + 16;
  return { x: px, y: py, ...size };
}

/** Insert → Chart. Uses the selection (or the data around the active cell). */
export function insertChart(type: SheetChartType | 'recommended', onNewSheet = false) {
  const s = useStore.getState();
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
  let summarize = suggestSummary(read, rg) ?? undefined;
  if (summarize && rg.c1 === rg.c2) {
    // one column selected: use the whole table/region around it, so the chart can also sum or average other columns
    const t = s.wb.tables.find(x => x.sheetId === sheet.id && rg.c1 >= x.c1 && rg.c1 <= x.c2 && rg.r2 >= x.headerRow && rg.r1 <= x.endRow);
    const wide = t ? { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 } : tightRange(read, currentRegion(sheet, Math.min(rg.r2, rg.r1 + 1), rg.c1));
    if (wide.c2 > wide.c1) { summarize = { ...summarize, by: rg.c1 - wide.c1 }; rg = wide; }
  }
  const d = summarize ? summarizeData(read, rg, summarize) : chartData(read, rg, defaultSeriesInRows(rg));
  if (!d.series.length || d.series.every(x => x.values.every(v => v === null))) { blank(); return; }
  const longLabels = d.categories.some(c => c.length > 12) || d.categories.length > 8;
  const kind = type !== 'recommended' ? type : summarize ? (longLabels ? 'bar' : 'column') : recommendChart(read, rg);
  const tall = summarize && kind === 'bar' ? Math.min(560, 120 + d.categories.length * 26) : 290;
  const chart: SheetChart = {
    id: newId('ch'), type: kind, source: { sheetId: sheet.id, range: rg }, x: 0, y: 0, w: 520, h: tall, seriesInRows: summarize ? undefined : defaultSeriesInRows(rg),
    summarize, title: summarize ? d.series[0].name.replace(/^(Sum|Average|Min|Max|Distinct count) of (.*)$/, (_m, f, v) => `${f} of ${v} by ${rangeHeaders(read, rg)[summarize.by]}`) : undefined,
    dataLabels: summarize ? true : undefined,
  };
  place(chart);
}

// ── on-sheet layer ────────────────────────────────────────────────────────

interface LayerProps { sheet: Sheet; zoom: number; scroll: { x: number; y: number }; left: number; top: number; width: number; height: number }

export function SheetChartLayer({ sheet, zoom, scroll, left, top, width, height }: LayerProps) {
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
      <div className="pointer-events-none absolute z-[11] overflow-hidden" style={{ left, top, width, height }}>
        {charts.map(ch => (
          <ChartBox key={ch.id} ch={ch} sheetId={sheet.id} zoom={zoom} scroll={scroll} selected={selected === ch.id}
            onSelect={() => setSelected(ch.id)} onEdit={() => setEditing(ch.id)} />
        ))}
      </div>
      {editChart && <ChartDialog sheetId={sheet.id} chart={editChart} onClose={() => setEditing(null)} />}
    </>
  );
}

function ChartBox({ ch, sheetId, zoom, scroll, selected, onSelect, onEdit }: { ch: SheetChart; sheetId: string; zoom: number; scroll: { x: number; y: number }; selected: boolean; onSelect: () => void; onEdit: () => void }) {
  const wb = useStore(s => s.wb);
  const engine = useStore(s => s.engine);
  const gen = useStore(s => s.gen);
  const [draft, setDraft] = useState<{ x: number; y: number; w: number; h: number } | null>(null);
  const drag = useRef<{ mode: 'move' | 'size'; sx: number; sy: number; orig: { x: number; y: number; w: number; h: number } } | null>(null);
  const boxRef = useRef<HTMLDivElement>(null);
  const data = useMemo(() => dataForChart(readerFor(wb, engine, ch.source.sheetId), ch), [wb, engine, gen, ch.source, ch.seriesInRows, ch.summarize]); // eslint-disable-line react-hooks/exhaustive-deps
  const cfg = useMemo(() => chartConfig(ch, data), [ch, data]);
  const g = draft ?? ch;
  const update = (patch: Partial<SheetChart>, label: string) => useStore.getState().updateSheet(sheetId, s => ({ ...s, charts: (s.charts ?? []).map(c => (c.id === ch.id ? { ...c, ...patch } : c)) }), label);
  const remove = () => useStore.getState().updateSheet(sheetId, s => ({ ...s, charts: (s.charts ?? []).filter(c => c.id !== ch.id) }), 'Delete chart');

  const onPointerDown = (e: React.PointerEvent, mode: 'move' | 'size') => {
    if (e.button !== 0) return;
    e.stopPropagation();
    if (!selected) { onSelect(); boxRef.current?.focus(); if (e.pointerType === 'touch' && mode === 'move') return; }
    boxRef.current?.focus();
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
    <div ref={boxRef} data-sheet-chart tabIndex={0} role="figure" aria-label={ch.title || 'Chart'}
      className={cx('pointer-events-auto absolute flex flex-col rounded-md border bg-white shadow-sm outline-none', selected ? 'border-blue-500 ring-2 ring-blue-500/30' : 'border-slate-300')}
      style={{ left: g.x * zoom - scroll.x, top: g.y * zoom - scroll.y, width: g.w * zoom, height: g.h * zoom, touchAction: selected ? 'none' : 'auto', cursor: selected ? 'move' : 'default' }}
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
      {(ch.title || ch.summarize) && <div className="shrink-0 truncate px-3 pt-2 text-center font-semibold text-slate-800" style={{ fontSize: Math.max(11, 14 * zoom) }}>{ch.title ?? data.series[0]?.name}</div>}
      <div className="min-h-0 flex-1 p-2">
        {ch.blank ? (
          <div className="flex h-full flex-col items-center justify-center gap-2 text-center text-xs text-slate-500">
            <BarChart3 className="h-8 w-8 text-slate-300" />
            <span>Empty chart. Choose what to show.</span>
            <button type="button" className="pointer-events-auto rounded-md border border-blue-600 px-2.5 py-1 font-medium text-blue-700 hover:bg-blue-50" onPointerDown={e => e.stopPropagation()} onClick={onEdit}>Choose data</button>
          </div>
        ) : data.series.length ? <Chart type={cfg.type} data={cfg.data} options={cfg.options} /> : <div className="flex h-full items-center justify-center text-xs text-slate-400">No numbers in {rangeToA1(ch.source.range)}</div>}
      </div>
      {selected && (
        <>
          <div className="absolute -top-9 right-0 flex gap-1 rounded-md border border-slate-200 bg-white p-0.5 shadow" onPointerDown={e => e.stopPropagation()}>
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

function ChartDialog({ sheetId, chart, onClose }: { sheetId: string; chart: SheetChart; onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const src = wb.sheets.find(s => s.id === chart.source.sheetId);
  const [type, setType] = useState(chart.type);
  const [title, setTitle] = useState(chart.title ?? '');
  const [ref, setRef] = useState(`${src && src.id !== sheetId ? `'${src.name}'!` : ''}${rangeToA1(chart.source.range)}`);
  const [rowsSeries, setRowsSeries] = useState(!!chart.seriesInRows);
  const [legend, setLegend] = useState(chart.legend ?? 'auto');
  const [labels, setLabels] = useState(!!chart.dataLabels);
  const [trend, setTrend] = useState(!!chart.trendline);
  const engine = useStore(s => s.engine);
  // an empty chart opens with the grouping picker showing and nothing chosen yet
  const [summ, setSumm] = useState(chart.summarize ?? (chart.blank ? { by: -1, fn: 'count' as SummarizeFn } : null));
  const headers = useMemo(() => {
    const bang = ref.lastIndexOf('!');
    const sh = bang > 0 ? wb.sheets.find(x => x.name.toLowerCase() === ref.slice(0, bang).replace(/^'|'$/g, '').toLowerCase()) : wb.sheets.find(x => x.id === sheetId);
    const rg = parseRange(bang > 0 ? ref.slice(bang + 1) : ref);
    return sh && rg ? rangeHeaders(readerFor(wb, engine, sh.id), rg) : [];
  }, [wb, engine, ref, sheetId]);
  const [err, setErr] = useState('');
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
    if (summ && summ.by < 0) { setErr('Pick the column to show along the chart (Group by).'); return; }
    useStore.getState().updateSheet(sheetId, s => ({
      ...s, charts: (s.charts ?? []).map(c => (c.id === chart.id ? {
        ...c, type, title: title.trim() || undefined, source: { sheetId: srcId, range: rg }, seriesInRows: rowsSeries,
        legend: legend === 'auto' ? undefined : (legend as SheetChart['legend']), dataLabels: labels || undefined, trendline: trend || undefined,
        summarize: summ ?? undefined, blank: undefined,
      } : c)),
    }), 'Edit chart');
    onClose();
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><BarChart3 className="h-4 w-4 text-blue-600" />Chart</span>} onClose={onClose} width={520}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={save}>Apply</Btn></>}>
      <div className="space-y-3">
        <Field group label="Chart type">
          <div className="grid grid-cols-2 gap-1 sm:grid-cols-3">
            {CHART_TYPES.map(t => <button type="button" key={t.type} onClick={() => setType(t.type)} className={cx('rounded-md border px-2 py-1.5 text-left text-xs', type === t.type ? 'border-blue-600 bg-blue-50 font-medium text-blue-800' : 'border-slate-200 text-slate-700 hover:bg-slate-50')}>{t.label}</button>)}
          </div>
        </Field>
        <Field label="Chart title"><TextInput value={title} onChange={e => setTitle(e.target.value)} placeholder="None" /></Field>
        <Field label="Data range" hint={err ? <span className="text-red-600">{err}</span> : 'Headings in the first row become series names; text or dates in the first column become categories.'}>
          <TextInput value={ref} onChange={e => { setRef(e.target.value); setErr(''); }} className="font-mono" />
        </Field>
        <Field label="Legend"><Select value={legend} onChange={v => setLegend(v as typeof legend)} options={[{ value: 'auto', label: 'Automatic' }, { value: 'top', label: 'Top' }, { value: 'bottom', label: 'Bottom' }, { value: 'right', label: 'Right' }, { value: 'none', label: 'None' }]} /></Field>
        <div className="flex flex-wrap gap-y-2">
          <Checkbox checked={rowsSeries} onChange={setRowsSeries} label="Series in rows (switch row/column)" />
          <Checkbox checked={labels} onChange={setLabels} label="Data labels" />
          {!['pie', 'donut', 'scatter'].includes(type) && <Checkbox checked={trend} onChange={setTrend} label="Linear trendline" />}
        </div>
        <div className="rounded-lg border border-slate-200 p-3">
          <Checkbox checked={!!summ} onChange={b => setSumm(b ? { by: 0, fn: 'count' } : null)} label="Group identical values (count, sum, average… per value)" />
          {summ && (
            <div className="mt-2 grid gap-2 sm:grid-cols-3">
              <Field label="Group by"><Select value={String(summ.by)} onChange={v => { setSumm({ ...summ, by: +v }); setErr(''); }} options={[...(summ.by < 0 ? [{ value: '-1', label: 'Choose…' }] : []), ...headers.map((h, i) => ({ value: String(i), label: h }))]} /></Field>
              <Field label="Calculate"><Select value={summ.fn} onChange={v => setSumm({ ...summ, fn: v as SummarizeFn, value: v === 'count' ? summ.value : summ.value ?? headers.findIndex((_, i) => i !== summ.by) })} options={(Object.keys(SUMMARIZE_LABEL) as SummarizeFn[]).map(f => ({ value: f, label: SUMMARIZE_LABEL[f] }))} /></Field>
              <Field label="Of"><Select value={summ.value === undefined ? '' : String(summ.value)} onChange={v => setSumm({ ...summ, value: v === '' ? undefined : +v, fn: v === '' ? 'count' : summ.fn })} options={[{ value: '', label: 'Rows' }, ...headers.map((h, i) => ({ value: String(i), label: h })).filter(o => +o.value !== summ.by)]} /></Field>
            </div>
          )}
        </div>
      </div>
    </Modal>
  );
}
