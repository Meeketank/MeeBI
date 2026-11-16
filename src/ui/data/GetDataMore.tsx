// Get data forms for the connectors that work without the desktop app: Excel, CSV, JSON, XML,
// Parquet and SQLite files (kept as refreshable queries), files at a link (Excel online, Google Sheets, any CSV / JSON / XML / Parquet URL)
// and OData feeds. Each ends in the query editor like the other sources.

import { useRef, useState } from 'react';
import { FileUp } from 'lucide-react';
import { useStore } from '../../store/store';
import { Btn, Select, TextInput, Field, Checkbox, cx } from '../common';
import type { DataFormat, HttpHeader, QuerySource, SavedQuery } from '../../engine/queries';
import type { Frame } from '../../engine/pipeline';
import { FORMAT_LABEL, formatFromName, sniffFormat } from '../../io/connectors';
import { bytesToFrame, download, linkToFrame, probeOData, rememberFile, sqliteTables, type Download } from '../../io/connectorSources';
import { headersForSaving } from '../../io/rest';
import { nameFromUrl } from '../../io/web';
import { newQuery } from './queryRuntime';
import { canKeepLocalFiles, pickLocalFile } from '../../io/localFiles';

const FILE_EXTS = ['.csv', '.tsv', '.txt', '.prn', '.xlsx', '.xlsm', '.xlsb', '.xls', '.xltx', '.xltm', '.ods', '.fods', '.numbers', '.dbf', '.slk', '.dif', '.json', '.jsonl', '.ndjson', '.xml', '.parquet', '.pq', '.sqlite', '.sqlite3', '.db', '.db3', '.s3db', '.sl3'];
import { HeadersEditor } from './GetData';

const dateOrder = () => (useStore.getState().wb.settings.dateOrder === 'mdy' ? 'mdy' : 'dmy');

function Preview({ busy, err, frame }: { busy: boolean; err: string; frame: Frame | null }) {
  if (busy) return <div className="text-sm text-slate-500">Reading…</div>;
  if (err) return <div className="rounded-lg bg-red-50 p-3 text-sm text-red-700">{err}</div>;
  if (!frame) return null;
  return (
    <div className="rounded-lg bg-emerald-50 p-3 text-sm text-emerald-800">
      Found {frame.rows.length.toLocaleString()} row{frame.rows.length === 1 ? '' : 's'} and {frame.headers.length} column{frame.headers.length === 1 ? '' : 's'}.
      {!!frame.headers.length && <span className="mt-1 block truncate text-xs text-emerald-700">{frame.headers.slice(0, 12).join(', ')}{frame.headers.length > 12 ? ', ...' : ''}</span>}
    </div>
  );
}

/** Records path, table and expand options shared by the file and link forms. */
function ShapeOptions({ format, path, setPath, expand, setExpand, tables, table, setTable }: { format: DataFormat | 'auto'; path: string; setPath: (s: string) => void; expand: boolean; setExpand: (b: boolean) => void; tables: string[] | null; table: string; setTable: (s: string) => void }) {
  return (
    <>
      {(format === 'json' || format === 'xml' || format === 'auto') && (
        <div className="grid gap-3 sm:grid-cols-2">
          <Field label={format === 'xml' ? 'Element that makes a row (optional)' : 'Path to the records (optional)'} hint={format === 'xml' ? 'For example book. Left empty, MeeBI finds the repeating element.' : 'For example data.items. Left empty, MeeBI finds the biggest list.'}>
            <TextInput value={path} onChange={e => setPath(e.target.value)} placeholder={format === 'xml' ? 'book' : 'data.items'} />
          </Field>
          <div className="flex items-end pb-1"><Checkbox checked={expand} onChange={setExpand} label="Turn nested lists into rows" /></div>
        </div>
      )}
      {tables && (
        <Field label="Table">{tables.length ? <Select value={table} onChange={setTable} options={tables.map(t => ({ value: t, label: t }))} /> : <span className="text-sm text-slate-500">This database has no tables.</span>}</Field>
      )}
    </>
  );
}

export function FileForm({ onDone }: { onDone: (q: SavedQuery) => void }) {
  const input = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState<File | null>(null);
  const [bytes, setBytes] = useState<Uint8Array | null>(null);
  const [format, setFormat] = useState<DataFormat>('json');
  const [path, setPath] = useState('');
  const [expand, setExpand] = useState(true);
  const [tables, setTables] = useState<string[] | null>(null);
  const [table, setTable] = useState('');
  const [state, setState] = useState<{ busy: boolean; err: string; frame: Frame | null }>({ busy: false, err: '', frame: null });
  const opts = (t = table) => ({ recordsPath: path.trim() || undefined, table: t || undefined, expand, name: file?.name });
  const test = async (b = bytes, fmt = format, t = table) => {
    if (!b) return;
    setState({ busy: true, err: '', frame: null });
    try { setState({ busy: false, err: '', frame: await bytesToFrame(b, fmt, opts(t), dateOrder()) }); }
    catch (e) { setState({ busy: false, err: (e as Error).message, frame: null }); }
  };
  const pick = async (f: File) => {
    const b = new Uint8Array(await f.arrayBuffer());
    const fmt = formatFromName(f.name) ?? sniffFormat(b, f.type, f.name);
    setFile(f); setBytes(b); setFormat(fmt); setTables(null); setTable('');
    let t = '';
    if (fmt === 'sqlite') {
      try { const ts = sqliteTables(b); setTables(ts); t = ts[0] ?? ''; setTable(t); }
      catch (e) { setState({ busy: false, err: (e as Error).message, frame: null }); return; }
    }
    void test(b, fmt, t);
  };
  const choose = async () => {
    const f = await pickLocalFile(FILE_EXTS);
    if (f === undefined) input.current?.click();
    else if (f) void pick(f);
  };
  const go = () => {
    if (!file) return;
    const key = rememberFile(file);
    const src: QuerySource = { kind: 'file', fileName: file.name, ...(key !== file.name ? { fileKey: key } : {}), format, recordsPath: path.trim() || undefined, table: table || undefined, expand: format === 'json' || format === 'xml' ? expand : undefined };
    onDone(newQuery(format === 'sqlite' && table ? table : file.name.replace(/\.[a-z0-9]+$/i, ''), src));
  };
  return (
    <div className="space-y-3">
      <input ref={input} type="file" hidden accept={FILE_EXTS.join(',')} onChange={e => { const f = e.target.files?.[0]; if (f) void pick(f); e.target.value = ''; }} />
      <div className="flex items-center gap-2">
        <Btn variant="primary" onClick={() => void choose()}><FileUp className="h-4 w-4" />{file ? 'Pick another file' : 'Pick a file'}</Btn>
        {file && <span className="truncate text-sm text-slate-600">{file.name} ({FORMAT_LABEL[format]})</span>}
      </div>
      {file && <ShapeOptions format={format} path={path} setPath={setPath} expand={expand} setExpand={setExpand} tables={tables} table={table} setTable={t => { setTable(t); void test(bytes, format, t); }} />}
      <Preview {...state} />
      <p className="text-xs text-slate-500">Excel, CSV, JSON, XML, Parquet and SQLite files are read on this computer; nothing is uploaded. {canKeepLocalFiles() ? 'Refresh reads the file again as it is on disk, so save over it and refresh to bring in the changes (the browser may ask for permission once per visit).' : 'In this browser you pick the file again when you refresh.'}</p>
      <div className="flex justify-end gap-2">
        {file && format !== 'sqlite' && format !== 'parquet' && <Btn disabled={state.busy} onClick={() => void test()}>Test</Btn>}
        <Btn variant="primary" disabled={!file || state.busy || !!state.err} onClick={go}>Continue to query editor</Btn>
      </div>
    </div>
  );
}

export function LinkForm({ onDone }: { onDone: (q: SavedQuery) => void }) {
  const [url, setUrl] = useState('');
  const [format, setFormat] = useState<DataFormat | 'auto'>('auto');
  const [path, setPath] = useState('');
  const [expand, setExpand] = useState(true);
  const [tables, setTables] = useState<string[] | null>(null);
  const [table, setTable] = useState('');
  const [got, setGot] = useState<Download | null>(null);
  const [state, setState] = useState<{ busy: boolean; err: string; frame: Frame | null }>({ busy: false, err: '', frame: null });
  const source = (t = table): Extract<QuerySource, { kind: 'link' }> => ({ kind: 'link', url: url.trim(), format, recordsPath: path.trim() || undefined, table: t || undefined, expand });
  const test = async (t = table, reuse = got) => {
    setState({ busy: true, err: '', frame: null });
    try {
      const d = reuse ?? await download(url);
      setGot(d);
      const fmt = format === 'auto' ? sniffFormat(d.bytes, d.contentType, d.url) : format;
      let tt = t;
      if (fmt === 'sqlite' && !tables) { const ts = sqliteTables(d.bytes); setTables(ts); tt = t || ts[0] || ''; setTable(tt); }
      setState({ busy: false, err: '', frame: await linkToFrame(source(tt), dateOrder(), d) });
    } catch (e) { setState({ busy: false, err: (e as Error).message, frame: null }); }
  };
  const changed = () => { setGot(null); setTables(null); setTable(''); setState({ busy: false, err: '', frame: null }); };
  return (
    <div className="space-y-3">
      <div className="flex gap-2">
        <TextInput autoFocus aria-label="Link" placeholder="https://example.com/sales.parquet, a Google Sheets or OneDrive link" value={url} onChange={e => { setUrl(e.target.value); changed(); }} />
        <Select aria-label="Format" value={format} onChange={v => { setFormat(v as DataFormat | 'auto'); changed(); }} className="!w-40" options={[{ value: 'auto', label: 'Find out' }, ...(Object.keys(FORMAT_LABEL) as DataFormat[]).map(f => ({ value: f, label: FORMAT_LABEL[f] }))]} />
      </div>
      <ShapeOptions format={format} path={path} setPath={setPath} expand={expand} setExpand={setExpand} tables={tables} table={table} setTable={t => { setTable(t); void test(t); }} />
      <Preview {...state} />
      <p className="text-xs text-slate-500">Works with Google Sheets published to the web, Excel files shared from OneDrive or SharePoint with "anyone with the link", and any CSV, JSON, XML, Parquet or SQLite file a site lets other apps read. It downloads again only when you refresh.</p>
      <div className="flex justify-end gap-2">
        <Btn disabled={!url.trim() || state.busy} onClick={() => void test(table, null)}>Test</Btn>
        <Btn variant="primary" disabled={!url.trim() || state.busy} onClick={() => onDone(newQuery(table || nameFromUrl(url.trim()), source()))}>Continue to query editor</Btn>
      </div>
    </div>
  );
}

export function ODataForm({ onDone }: { onDone: (q: SavedQuery) => void }) {
  const [url, setUrl] = useState('');
  const [headers, setHeaders] = useState<HttpHeader[]>([]);
  const [maxPages, setMaxPages] = useState('1000');
  const [expand, setExpand] = useState(true);
  const [sets, setSets] = useState<string[] | null>(null);
  const [state, setState] = useState<{ busy?: boolean; err?: string; ok?: string }>({});
  const fullUrl = (u = url) => (/^https?:\/\//i.test(u.trim()) ? u.trim() : `https://${u.trim()}`);
  const source = (u = url): Extract<QuerySource, { kind: 'odata' }> => ({ kind: 'odata', url: fullUrl(u), headers: headersForSaving(fullUrl(u), headers), maxPages: Math.max(1, +maxPages || 1000), expand });
  const test = async (u = url) => {
    setState({ busy: true });
    try {
      const r = await probeOData(source(u));
      if ('sets' in r) { setSets(r.sets); setState({ ok: `This is the feed itself, with ${r.sets.length} table${r.sets.length === 1 ? '' : 's'}. Pick one.` }); }
      else setState({ ok: `Found ${r.count.toLocaleString()} record${r.count === 1 ? '' : 's'} on the first page${r.more ? '; more pages follow' : ''}.` });
    } catch (e) { setState({ err: (e as Error).message }); }
  };
  const pickSet = (s: string) => { const next = new URL(s, fullUrl().replace(/\/?$/, '/')).toString(); setUrl(next); setSets(null); void test(next); };
  return (
    <div className="space-y-3">
      <TextInput autoFocus aria-label="OData feed" placeholder="https://services.odata.org/V4/Northwind/Northwind.svc/Orders" value={url} onChange={e => { setUrl(e.target.value); setSets(null); setState({}); }} />
      <Field group label="Headers (for feeds that need a sign-in token)"><HeadersEditor headers={headers} set={setHeaders} /></Field>
      <div className="grid gap-3 sm:grid-cols-[160px_1fr]">
        <Field label="Most pages"><TextInput type="number" value={maxPages} onChange={e => setMaxPages(e.target.value)} /></Field>
        <div className="flex items-end pb-1"><Checkbox checked={expand} onChange={setExpand} label="Turn expanded lists ($expand) into rows" /></div>
      </div>
      {state.busy && <div className="text-sm text-slate-500">Asking the feed…</div>}
      {state.err && <div className="rounded-lg bg-red-50 p-3 text-sm text-red-700">{state.err}</div>}
      {state.ok && <div className="rounded-lg bg-emerald-50 p-3 text-sm text-emerald-800">{state.ok}</div>}
      {sets && (
        <div className="max-h-56 overflow-auto rounded-lg border border-slate-200">
          {sets.map(s => <button type="button" key={s} onClick={() => pickSet(s)} className={cx('block w-full px-3 py-1.5 text-left text-sm hover:bg-slate-50')}>{s}</button>)}
        </div>
      )}
      <p className="text-xs text-slate-500">Reads OData v2, v3 and v4 feeds (SharePoint lists, Dynamics, SAP and many open-data portals), following the next-page links. Add $filter or $select to the link to bring in less.</p>
      <div className="flex justify-end gap-2">
        <Btn disabled={!url.trim() || state.busy} onClick={() => void test()}>Test</Btn>
        <Btn variant="primary" disabled={!url.trim() || state.busy || !!sets} onClick={() => onDone(newQuery(nameFromUrl(fullUrl()), source()))}>Continue to query editor</Btn>
      </div>
    </div>
  );
}
