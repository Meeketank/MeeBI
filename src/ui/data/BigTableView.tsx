// A big table on screen: the rows stay in DuckDB and only the window being
// looked at is fetched (a few hundred rows at a time), so scrolling through ten
// million rows costs the same as scrolling through a thousand. Opening a big
// file runs in DuckDB's own worker with progress, so the page keeps answering.

import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { HardDrive, Layers, Link2, X, Zap } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Btn, cx } from '../common';
import type { AggregationDef, DateLevel, Raw, Table } from '../../engine/types';
import { newId } from '../../engine/address';
import { duckType } from '../../engine/bigQuery';
import { LEVEL_LABEL } from '../../engine/model';
import { formatValue } from '../../engine/format';
import { addSheet, createTable } from '../../engine/workbook';
import { BIG_PREVIEW_ROWS, bigPage } from '../../io/bigTables';
import type { BigSource } from '../../io/duck';

const ROW_H = 24;
const PAGE = 256;
const MAX_PAGES = 48;
/** Browsers cap how tall an element can be, so very long tables scroll on a scaled track. */
const MAX_TRACK = 12_000_000;

const size = (b: number) => (b > 1e9 ? `${(b / 1e9).toFixed(1)} GB` : b > 1e6 ? `${(b / 1e6).toFixed(1)} MB` : `${Math.max(1, Math.round(b / 1e3))} KB`);

/**
 * Open a CSV, Parquet or JSON file as a big table: DuckDB reads it in its worker (with progress on
 * the loading screen), a preview goes into a new sheet so the model knows the columns, and the
 * table is marked big so visuals and the grid go to DuckDB for the rows.
 */
export async function openBigTable(file: File): Promise<Table | null> {
  const s = useStore.getState();
  const ui = useUi.getState();
  ui.setLoading({ title: `Opening ${file.name}`, done: 0, stage: `Reading ${size(file.size)} in the background` });
  try {
    const d = await import('../../io/duck');
    const src = await d.openBigFile(file, undefined, (done, stage) => ui.setLoading({ done: done * 0.9, stage }));
    ui.setLoading({ done: 0.92, stage: 'Reading a preview of the rows' });
    const preview = await d.queryFrame(`SELECT * FROM "${src.name.replace(/"/g, '""')}" LIMIT ${BIG_PREVIEW_ROWS}`);
    const table = addBigTable(src, preview.headers, preview.rows, preview.formats);
    ui.setLoading(null);
    s.toast(`${file.name}: ${src.rows.toLocaleString()} rows stay in DuckDB${src.inMemory ? ' (loaded into its columnar store)' : ' (read from the file)'}. Visuals on it run there.`, 'success');
    if (table) void summarise(table).then(() => keep(table, file));
    return table;
  } catch (e) {
    ui.setLoading(null);
    s.toast(`Couldn't open ${file.name}: ${(e as Error).message}`, 'error');
    return null;
  }
}

/** Add and build summary tables in the background, so dashboards and Ask on millions of rows answer at once. */
async function summarise(table: Table) {
  try {
    if ((useStore.getState().wb.aggregations ?? []).some(a => a.tableId === table.id)) return;
    const { suggestAggregations, warmAggregations } = await import('../../io/bigTables');
    const defs = await suggestAggregations(table);
    if (!defs.length) return;
    useStore.getState().commit('Summary tables', wb => ({ ...wb, aggregations: [...(wb.aggregations ?? []), ...defs] }));
    await warmAggregations(table, defs);
  } catch (e) { console.warn('summary tables', e); }
}

/** Keep a copy in the browser's own storage, so the table is still there after a reload. */
async function keep(table: Table, file: File) {
  const { keepBigSource } = await import('../../io/duck');
  if (await keepBigSource(table.big!.view, file)) useStore.getState().toast(`${table.name} is kept in this browser, so it opens again after a reload without picking the file.`, 'info');
}

/** Put a big source into the workbook as a sheet holding the preview and a table marked big. */
export function addBigTable(src: BigSource, headers: string[], rows: Raw[][], formats?: (string | undefined)[]): Table | null {
  const s = useStore.getState();
  if (!s.started) s.newWorkbook();
  let made: Table | null = null;
  useStore.getState().commit(`Open ${src.fileName}`, wb => {
    const r = addSheet(wb, src.name, [headers, ...rows]);
    const colStyles = { ...r.sheet.colStyles };
    formats?.forEach((f, c) => { if (f) colStyles[c] = { ...(colStyles[c] ?? {}), nf: f }; });
    const w1 = { ...r.wb, sheets: r.wb.sheets.map(sh => (sh.id === r.sheet.id ? { ...sh, colStyles } : sh)) };
    const t = createTable(w1, r.sheet.id, { r1: 0, c1: 0, r2: Math.max(1, rows.length), c2: Math.max(0, headers.length - 1) }, src.name);
    made = { ...t.table, big: { view: src.name, fileName: src.fileName, kind: src.kind, rows: src.rows, bytes: src.bytes, columns: src.columns, inMemory: src.inMemory } };
    return { ...t.wb, tables: t.wb.tables.map(x => (x.id === t.table.id ? made! : x)) };
  });
  const sheetId = (made as Table | null)?.sheetId;
  if (sheetId) useStore.getState().setActiveSheet(sheetId);
  return made;
}

function pickFile(accept: string): Promise<File | null> {
  return new Promise(resolve => {
    const input = document.createElement('input');
    input.type = 'file'; input.accept = accept;
    input.onchange = () => resolve(input.files?.[0] ?? null);
    input.addEventListener('cancel', () => resolve(null));
    input.click();
  });
}

export function BigTableView({ table }: { table: Table }) {
  const big = table.big!;
  const total = big.rows;
  const box = useRef<HTMLDivElement>(null);
  const [view, setView] = useState({ top: 0, h: 600 });
  const [open, setOpen] = useState<boolean | null>(null);
  const [, bump] = useState(0);
  const [aggOpen, setAggOpen] = useState(false);
  const aggCount = useStore(s => (s.wb.aggregations ?? []).filter(a => a.tableId === table.id).length);
  const pages = useRef(new Map<number, Raw[][]>());
  const asked = useRef(new Set<number>());
  const formats = useRef<(string | undefined)[]>([]);
  const gen = useRef(0);

  useEffect(() => {
    let live = true;
    pages.current.clear(); asked.current.clear(); gen.current++;
    // after a reload the copy kept in this browser opens by itself
    void import('../../io/duck').then(d => d.restoreBigSource(big.view, big.rows)).then(ok => { if (live) setOpen(ok); });
    return () => { live = false; };
  }, [big.view, open]);

  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setView(v => ({ ...v, h: el.clientHeight })));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // scaled scrolling: the track is at most MAX_TRACK pixels and maps onto every row
  const fullH = total * ROW_H;
  const trackH = Math.min(fullH, MAX_TRACK);
  const visible = Math.ceil(view.h / ROW_H) + 1;
  const maxFirst = Math.max(0, total - visible + 1);
  const first = trackH > view.h ? Math.min(maxFirst, Math.floor((view.top / Math.max(1, trackH - view.h)) * maxFirst)) : 0;

  const fetchPages = useCallback(() => {
    if (!open) return;
    const p1 = Math.floor(first / PAGE), p2 = Math.floor((first + visible) / PAGE);
    for (let p = p1; p <= p2; p++) {
      if (pages.current.has(p) || asked.current.has(p)) continue;
      asked.current.add(p);
      const g = gen.current;
      void bigPage(table, p * PAGE, PAGE).then(f => {
        if (g !== gen.current) return;
        formats.current = f.formats ?? [];
        pages.current.set(p, f.rows);
        asked.current.delete(p);
        // keep memory flat: forget the pages furthest from where the user is
        if (pages.current.size > MAX_PAGES) {
          const far = [...pages.current.keys()].sort((a, b) => Math.abs(b - p1) - Math.abs(a - p1)).slice(0, pages.current.size - MAX_PAGES);
          for (const k of far) pages.current.delete(k);
        }
        bump(n => n + 1);
      }).catch(() => asked.current.delete(p));
    }
  }, [first, visible, open, table]);

  useEffect(() => { const t = setTimeout(fetchPages, 40); return () => clearTimeout(t); }, [fetchPages]);

  const reconnect = async () => {
    const f = await pickFile('.csv,.tsv,.txt,.parquet,.pq,.json,.jsonl,.ndjson,.gz');
    if (!f) return;
    const ui = useUi.getState();
    ui.setLoading({ title: `Reconnecting ${f.name}`, done: 0, stage: 'Reading in the background' });
    try {
      const d = await import('../../io/duck');
      const src = await d.openBigFile(f, big.view, (done, stage) => ui.setLoading({ done, stage }));
      useStore.getState().commit(`Reconnect ${f.name}`, wb => ({ ...wb, tables: wb.tables.map(t => (t.id === table.id ? { ...t, big: { ...big, fileName: f.name, rows: src.rows, bytes: src.bytes, columns: src.columns, inMemory: src.inMemory } } : t)) }));
      setOpen(true);
    } catch (e) { useStore.getState().toast(`Couldn't open ${f.name}: ${(e as Error).message}`, 'error'); }
    finally { ui.setLoading(null); }
  };

  const widths = useMemo(() => big.columns.map(c => Math.min(260, Math.max(90, c.name.length * 8 + 28))), [big.columns]);
  const numW = Math.max(56, String(total).length * 8 + 16);
  const rows: { i: number; r: Raw[] | null }[] = [];
  for (let i = first; i < Math.min(total, first + visible); i++) rows.push({ i, r: pages.current.get(Math.floor(i / PAGE))?.[i % PAGE] ?? null });
  const show = (v: Raw, c: number) => (v === null ? '' : typeof v === 'number' ? (formats.current[c] ? formatValue(v, formats.current[c]!).text : String(Math.round(v * 1e6) / 1e6)) : String(v));

  return (
    <div className="flex min-h-0 flex-1 flex-col bg-white">
      <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 bg-slate-50 px-3 py-1.5 text-xs text-slate-600">
        <HardDrive className="h-3.5 w-3.5 text-violet-600" />
        <span className="font-semibold text-slate-800">{table.name}</span>
        <span>{total.toLocaleString()} rows · {big.columns.length} columns{big.bytes ? ` · ${size(big.bytes)}` : ''} · {big.inMemory ? 'in DuckDB\'s columnar store' : 'read from the file'}</span>
        <span className="flex items-center gap-1 text-emerald-700"><Zap className="h-3 w-3" />Visuals on this table run in DuckDB</span>
        <div className="flex-1" />
        <Btn size="sm" onClick={() => setAggOpen(o => !o)} title="Pre-aggregated copies of this table that visuals use automatically when their grain allows"><Layers className="h-3.5 w-3.5" />Summary tables{aggCount ? ` (${aggCount})` : ''}</Btn>
        {open === false && <Btn onClick={() => void reconnect()}><Link2 className="h-3.5 w-3.5" />Open {big.fileName} again to show the rows</Btn>}
      </div>
      {aggOpen && <AggregationsPanel table={table} onClose={() => setAggOpen(false)} />}
      <div ref={box} className="relative min-h-0 flex-1 overflow-auto" onScroll={e => { const t = e.currentTarget.scrollTop; setView(v => (v.top === t ? v : { ...v, top: t })); }}>
        <div style={{ height: trackH + ROW_H, width: numW + widths.reduce((a, b) => a + b, 0) }} className="relative">
          <div className="sticky top-0 z-10 flex border-b border-slate-300 bg-slate-100 text-xs font-semibold text-slate-700" style={{ height: ROW_H }}>
            <div className="shrink-0 border-r border-slate-300" style={{ width: numW }} />
            {big.columns.map((c, j) => <div key={c.name} title={`${c.name} (${c.type.toLowerCase()})`} className="shrink-0 truncate border-r border-slate-200 px-2 leading-6" style={{ width: widths[j] }}>{c.name}</div>)}
          </div>
          <div className="absolute left-0" style={{ top: ROW_H + view.top }}>
            {rows.map(({ i, r }) => (
              <div key={i} className="flex border-b border-slate-100 text-xs" style={{ height: ROW_H }}>
                <div className="shrink-0 border-r border-slate-200 bg-slate-50 pr-2 text-right leading-6 text-slate-400 tabular-nums" style={{ width: numW }}>{(i + 1).toLocaleString()}</div>
                {big.columns.map((_, c) => {
                  const v = r ? r[c] ?? null : null;
                  return <div key={c} className={cx('shrink-0 truncate border-r border-slate-100 px-2 leading-6', typeof v === 'number' && 'text-right tabular-nums', !r && 'text-slate-300')} style={{ width: widths[c] }}>{r ? show(v, c) : open === false ? '' : '...'}</div>;
                })}
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}

/** Define the summary tables of a big table: group-by columns, with dates at a level. */
function AggregationsPanel({ table, onClose }: { table: Table; onClose: () => void }) {
  const aggs = useStore(s => (s.wb.aggregations ?? []).filter(a => a.tableId === table.id));
  const cols = table.big!.columns;
  const [pick, setPick] = useState<Record<string, DateLevel | '' | undefined>>({});
  const chosen = Object.entries(pick).filter(([, v]) => v !== undefined);
  const save = (next: AggregationDef[]) => useStore.getState().commit('Summary tables', wb => ({ ...wb, aggregations: [...(wb.aggregations ?? []).filter(a => a.tableId !== table.id), ...next] }));
  const add = () => {
    if (!chosen.length) return;
    save([...aggs, { id: newId('agg'), tableId: table.id, groupBy: chosen.map(([column, lv]) => ({ column, ...(lv ? { dateLevel: lv } : {}) })) }]);
    setPick({});
  };
  const describe = (a: AggregationDef) => a.groupBy.map(g => (g.dateLevel ? `${g.column} (${LEVEL_LABEL[g.dateLevel]})` : g.column)).join(', ');
  return (
    <div className="border-b border-slate-200 bg-white px-3 py-2 text-xs text-slate-700">
      <div className="mb-1.5 flex items-center gap-2">
        <span className="font-semibold">Summary tables</span>
        <span className="text-slate-500">A visual whose categories, filters and values all fit a summary reads it instead of every row. Built in DuckDB the first time a visual needs it.</span>
        <div className="flex-1" />
        <button type="button" title="Close" onClick={onClose} className="rounded p-0.5 hover:bg-slate-100"><X className="h-3.5 w-3.5" /></button>
      </div>
      {aggs.map(a => (
        <div key={a.id} className="mb-1 flex items-center gap-2 rounded bg-slate-50 px-2 py-1">
          <Layers className="h-3 w-3 text-violet-600" /><span className="flex-1">Grouped by {describe(a)}</span>
          <button type="button" title="Remove this summary" onClick={() => save(aggs.filter(x => x.id !== a.id))} className="rounded p-0.5 hover:bg-slate-200"><X className="h-3 w-3" /></button>
        </div>
      ))}
      <div className="mt-1 flex flex-wrap items-center gap-x-3 gap-y-1">
        <span className="text-slate-500">Group by:</span>
        {cols.map(c => {
          const on = pick[c.name] !== undefined;
          const isDate = duckType(c.type) === 'date';
          return (
            <span key={c.name} className="flex items-center gap-1">
              <label className="flex items-center gap-1"><input type="checkbox" checked={on} onChange={e => setPick(p => ({ ...p, [c.name]: e.target.checked ? (isDate ? 'yearMonth' : '') : undefined }))} />{c.name}</label>
              {on && isDate && (
                <select aria-label={`${c.name} level`} value={pick[c.name] ?? ''} onChange={e => setPick(p => ({ ...p, [c.name]: e.target.value as DateLevel | '' }))} className="h-6 rounded border border-slate-300 px-1">
                  <option value="">Each date</option>{(['day', 'yearMonth', 'quarter', 'year'] as DateLevel[]).map(l => <option key={l} value={l}>{LEVEL_LABEL[l]}</option>)}
                </select>
              )}
            </span>
          );
        })}
        <Btn size="sm" variant="primary" disabled={!chosen.length} onClick={add}>Add summary</Btn>
      </div>
    </div>
  );
}
