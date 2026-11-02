// Big data: open CSV, Parquet or JSON files of any size in DuckDB (it reads
// them from disk in slices in a background worker), explore them with SQL,
// and bring only the result into the workbook.

import { useEffect, useRef, useState } from 'react';
import { HardDrive, Play, Square, Upload, Table2, Download, Wand2, ChevronRight, ChevronDown, Zap } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, cx } from '../common';
import type { Frame } from '../../engine/pipeline';
import { formatValue } from '../../engine/format';
import type { BigSource, SqlResult } from '../../io/duck';
import { syncWorkbookTables, MAX_SHEET_ROWS } from '../../io/sources';
import { newQuery, openQueryEditor, loadQuery, runContext } from './queryRuntime';

const BIG_ACCEPT = '.csv,.tsv,.txt,.parquet,.pq,.json,.jsonl,.ndjson,.gz';
const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';

function pickFiles(): Promise<File[]> {
  return new Promise(resolve => {
    const input = document.createElement('input');
    input.type = 'file'; input.multiple = true; input.accept = BIG_ACCEPT;
    input.onchange = () => resolve([...(input.files ?? [])]);
    input.addEventListener('cancel', () => resolve([]));
    input.click();
  });
}

const size = (b: number) => (b > 1e9 ? `${(b / 1e9).toFixed(1)} GB` : b > 1e6 ? `${(b / 1e6).toFixed(1)} MB` : `${Math.max(1, Math.round(b / 1e3))} KB`);

export function BigDataDialog({ onClose, files: initialFiles }: { onClose: () => void; files?: File[] }) {
  const [sources, setSources] = useState<BigSource[]>([]);
  const [open, setOpen] = useState<string | null>(null);
  const [sql, setSql] = useState('');
  const [res, setRes] = useState<SqlResult | null>(null);
  const [err, setErr] = useState('');
  const [busy, setBusy] = useState<'' | 'engine' | 'open' | 'run' | 'load' | 'parquet'>('');
  const [loadedTables, setLoadedTables] = useState<string[]>([]);
  const area = useRef<HTMLTextAreaElement>(null);
  const tables = useStore(s => s.wb.tables);

  useEffect(() => {
    let live = true;
    void import('../../io/duck').then(d => { if (live) setSources(d.bigSources()); });
    if (initialFiles?.length) void openFiles(initialFiles);
    return () => { live = false; };
  }, []);   // eslint-disable-line react-hooks/exhaustive-deps

  const openFiles = async (files: File[]) => {
    if (!files.length) return;
    setBusy('open'); setErr('');
    try {
      const d = await import('../../io/duck');
      let last: BigSource | null = null;
      for (const f of files) last = await d.openBigFile(f);
      { const why = d.bigMemoryNotice(); if (why) useStore.getState().toast(why, 'info', undefined, 15_000); }
      setSources(d.bigSources());
      if (last) { setOpen(last.name); const text = `SELECT *\nFROM ${qi(last.name)}`; setSql(text); await run(text); }
    } catch (e) { setErr(friendly(e)); }
    finally { setBusy(''); }
  };

  const run = async (text = sql) => {
    if (!text.trim()) return;
    setBusy('run'); setErr('');
    try {
      const d = await import('../../io/duck');
      await syncTables(text);
      setRes(await d.runBigSql(text, 1000));
    } catch (e) { setErr(friendly(e)); setRes(null); }
    finally { setBusy(''); }
  };

  /** Copy workbook tables the SQL mentions into the engine, so files and tables can be joined. */
  const syncTables = async (text: string) => {
    const used = await syncWorkbookTables(text, runContext());
    if (used.length) setLoadedTables(x => [...new Set([...x, ...used])]);
  };

  const main = sources.find(s => sql.toLowerCase().includes(s.name.toLowerCase())) ?? sources[0];
  const asQuery = () => main ? newQuery(main.name, { kind: 'bigfile', view: main.name, fileName: main.fileName, sql: sql.trim(), columns: res?.frame.headers ?? main.columns.map(c => c.name) }) : null;

  const load = async () => {
    const q = asQuery();
    if (!q) return;
    setBusy('load');
    try {
      const out = await loadQuery(q);
      useStore.getState().toast(`Loaded ${out.frame.rows.length.toLocaleString()} rows into ${q.name}.${out.note ? ` ${out.note}` : ''} It refreshes only when you click Refresh.`, out.note ? 'info' : 'success');
      useStore.getState().setView('sheet');
      onClose();
    } catch (e) { setErr(friendly(e)); }
    finally { setBusy(''); }
  };

  /** Keep the file in DuckDB and add it to the model as a big table (visuals on it run as SQL). */
  const addAsBigTable = async () => {
    if (!main) return;
    setBusy('load');
    try {
      const d = await import('../../io/duck');
      const { addBigTable } = await import('./BigTableView');
      const { BIG_PREVIEW_ROWS } = await import('../../io/bigTables');
      const preview = await d.queryFrame(`SELECT * FROM ${qi(main.name)} LIMIT ${BIG_PREVIEW_ROWS}`);
      if (addBigTable(main, preview.headers, preview.rows, preview.formats)) {
        useStore.getState().toast(`${main.name} is in the model as a big table: ${main.rows.toLocaleString()} rows stay in DuckDB and visuals on it run there.`, 'success');
        useStore.getState().setView('sheet');
        onClose();
      }
    } catch (e) { setErr(friendly(e)); }
    finally { setBusy(''); }
  };

  const saveParquet = async () => {
    setBusy('parquet');
    try {
      const d = await import('../../io/duck');
      await syncTables(sql);
      const bytes = await d.exportParquet(sql);
      const blob = new Blob([new Uint8Array(bytes)], { type: 'application/octet-stream' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob); a.download = `${main?.name ?? 'result'}.parquet`; a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 4000);
      useStore.getState().toast(`Saved ${size(bytes.length)} Parquet file.`, 'success');
    } catch (e) { setErr(friendly(e)); }
    finally { setBusy(''); }
  };

  const insert = (text: string) => {
    const el = area.current;
    if (!el) { setSql(s => s + text); return; }
    const a = el.selectionStart, b = el.selectionEnd;
    setSql(s => s.slice(0, a) + text + s.slice(b));
    requestAnimationFrame(() => { el.focus(); el.selectionStart = el.selectionEnd = a + text.length; });
  };

  return (
    <Modal width={1240} onClose={onClose}
      title={<span className="flex items-center gap-2"><HardDrive className="h-4 w-4 text-violet-600" />Big data (DuckDB)</span>}
      footer={<>
        <span className="mr-auto self-center text-xs text-slate-500">Runs on this computer in the background. Files are read from disk in slices and never uploaded.</span>
        <Btn disabled={!main || !!busy} title="Keep every row in DuckDB and build reports on it" onClick={() => void addAsBigTable()}><Zap className="h-3.5 w-3.5" />Add as big table</Btn>
        <Btn disabled={!res || !!busy} onClick={() => void saveParquet()}><Download className="h-3.5 w-3.5" />{busy === 'parquet' ? 'Saving…' : 'Save result as Parquet'}</Btn>
        <Btn disabled={!res || !!busy} onClick={() => { const q = asQuery(); if (q) { onClose(); setTimeout(() => openQueryEditor(q), 0); } }}><Wand2 className="h-3.5 w-3.5" />Shape in query editor</Btn>
        <Btn variant="primary" disabled={!res || !!busy} onClick={() => void load()}><Table2 className="h-3.5 w-3.5" />{busy === 'load' ? 'Loading…' : 'Load result to a sheet'}</Btn>
      </>}>
      <div className="grid min-h-[480px] gap-3 lg:grid-cols-[260px_1fr]">
        <div className="flex min-h-0 flex-col rounded-lg border border-slate-200 bg-slate-50/60 p-2">
          <Btn variant="primary" disabled={busy === 'open'} onClick={async () => openFiles(await pickFiles())}><Upload className="h-3.5 w-3.5" />{busy === 'open' ? 'Opening…' : 'Open big file'}</Btn>
          <p className="mt-1.5 px-1 text-[11px] text-slate-500">CSV, Parquet or JSON, any size. Several files can be joined in one query.</p>
          <div className="mt-2 min-h-0 flex-1 space-y-1 overflow-auto">
            {sources.map(s => (
              <div key={s.name} className="rounded-md bg-white text-sm shadow-sm ring-1 ring-slate-200">
                <button type="button" onClick={() => setOpen(o => (o === s.name ? null : s.name))} className="flex w-full items-center gap-1.5 px-2 py-1.5 text-left">
                  {open === s.name ? <ChevronDown className="h-3.5 w-3.5 text-slate-400" /> : <ChevronRight className="h-3.5 w-3.5 text-slate-400" />}
                  <span className="min-w-0 flex-1"><span className="block truncate font-medium text-slate-800">{s.name}</span><span className="block truncate text-[11px] text-slate-500">{s.rows.toLocaleString()} rows · {s.columns.length} columns · {size(s.bytes)} {s.kind.toUpperCase()}{s.inMemory ? ', loaded for speed' : ', read from disk'}</span></span>
                </button>
                {open === s.name && (
                  <div className="border-t border-slate-100 py-1">
                    {s.columns.map(c => <button type="button" key={c.name} title="Insert into the SQL" onClick={() => insert(qi(c.name))} className="flex w-full justify-between gap-2 px-3 py-0.5 text-left text-xs hover:bg-slate-50"><span className="truncate text-slate-700">{c.name}</span><span className="shrink-0 text-slate-400">{c.type.toLowerCase()}</span></button>)}
                  </div>
                )}
              </div>
            ))}
            {!!tables.length && (
              <div className="pt-2">
                <div className="px-1 pb-1 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Workbook tables</div>
                {tables.map(t => <button type="button" key={t.id} title="Insert into the SQL; it is copied into the engine when the query runs" onClick={() => insert(qi(t.name))} className="flex w-full items-center gap-1.5 rounded px-2 py-0.5 text-left text-xs text-slate-700 hover:bg-white"><Table2 className="h-3 w-3 text-slate-400" />{t.name}{loadedTables.includes(t.name) && <Zap className="h-3 w-3 text-emerald-600" />}</button>)}
              </div>
            )}
          </div>
        </div>
        <div className="flex min-w-0 flex-col">
          <textarea ref={area} value={sql} onChange={e => setSql(e.target.value)} spellCheck={false} rows={6} aria-label="SQL"
            onKeyDown={e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); void run(); } }}
            placeholder={'Open a big file, then write SQL. For example:\nSELECT region, SUM(amount) AS sales\nFROM sales\nGROUP BY region\nORDER BY sales DESC'}
            className="w-full resize-y rounded-lg border border-slate-300 bg-slate-900 p-3 font-mono text-xs leading-relaxed text-slate-100 placeholder:text-slate-500 focus:border-violet-500 focus:outline-none" />
          <div className="my-2 flex items-center gap-2">
            <Btn variant="primary" disabled={!sql.trim() || busy === 'run'} onClick={() => void run()}><Play className="h-3.5 w-3.5" />Run</Btn>
            {busy === 'run' && <Btn onClick={() => void import('../../io/duck').then(d => d.cancelBigSql())}><Square className="h-3.5 w-3.5" />Stop</Btn>}
            <span className="text-xs text-slate-500">Ctrl+Enter runs the query.</span>
            <div className="flex-1" />
            {res && <span className="text-xs text-slate-600">{res.total.toLocaleString()} rows in {(res.ms / 1000).toFixed(res.ms < 1000 ? 2 : 1)} s{res.truncated ? `, showing the first ${res.frame.rows.length.toLocaleString()}` : ''}{res.total > MAX_SHEET_ROWS ? '. Too many for a sheet: add GROUP BY or a filter before loading.' : ''}</span>}
          </div>
          {err && <div className="mb-2 rounded-lg bg-red-50 p-2.5 text-sm text-red-700">{err}</div>}
          <ResultGrid frame={res?.frame ?? null} empty={sources.length ? 'Run a query to see the result.' : 'Open a file to start. Nothing is loaded into the workbook until you choose Load.'} />
        </div>
      </div>
    </Modal>
  );
}

function friendly(e: unknown): string {
  const m = (e as Error)?.message ?? String(e);
  if (/WebAssembly|exception handling|wasm/i.test(m) && !/Binder|Parser|Catalog/i.test(m)) return 'This browser cannot run the big-data engine. Use a current Chrome, Edge, Firefox or Safari, or the MeeBI desktop app.';
  return m.replace(/^(Error|Binder Error|Parser Error|Catalog Error|Conversion Error|Invalid Input Error):\s*/i, '').split('\n')[0];
}

function ResultGrid({ frame, empty }: { frame: Frame | null; empty: string }) {
  if (!frame) return <div className="flex flex-1 items-center justify-center rounded-lg border border-dashed border-slate-300 text-sm text-slate-400">{empty}</div>;
  return (
    <div className="max-h-[380px] flex-1 overflow-auto rounded-lg border border-slate-200">
      <table className="text-xs">
        <thead className="sticky top-0 bg-slate-50"><tr>{frame.headers.map((h, i) => <th key={i} className="whitespace-nowrap border-b border-r border-slate-200 px-2.5 py-1.5 text-left font-semibold text-slate-700">{h}</th>)}</tr></thead>
        <tbody>
          {frame.rows.slice(0, 200).map((r, ri) => (
            <tr key={ri} className="border-b border-slate-100">
              {frame.headers.map((_, c) => { const v = r[c] ?? null; return <td key={c} className={cx('max-w-[240px] truncate whitespace-nowrap border-r border-slate-100 px-2.5 py-1', typeof v === 'number' && 'text-right tabular-nums', v === null && 'text-slate-300')}>{v === null ? 'null' : typeof v === 'number' ? (frame.formats?.[c] ? formatValue(v, frame.formats[c]!).text : String(Math.round(v * 1e6) / 1e6)) : String(v)}</td>; })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
