// Get data: one place to connect any source. Each source ends in the query
// editor, where the user shapes the data before it lands in a sheet.

import { useEffect, useRef, useState } from 'react';
import { ScanText, Database, FileSpreadsheet, FolderOpen, Globe, Braces, Webhook, HardDrive, Table2, Plus, X, Monitor, KeyRound, ChevronLeft, Search, RefreshCw, Pencil, Trash2, FileCode2, Link2, Share2, FileText, Copy } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, Select, TextInput, Field, Checkbox, cx } from '../common';
import { importIntoWorkbook } from '../shell/fileActions';
import type { DbKind, DbConnection, HttpHeader, Paging, QuerySource, SavedQuery } from '../../engine/queries';
import { DB_LABEL, DB_PORT, describeSource, SOURCE_LABEL } from '../../engine/queries';
import { canKeepLocalFolders, pickLocalFolder } from '../../io/localFiles';
import { dbBridge, folderBridge, tableSql, dbResultToFrame, type DbTableInfo } from '../../io/databases';
import { headersForSaving, fetchRestRecords, fetchGraphqlRecords } from '../../io/rest';
import { filterFolderFiles, folderName, rememberFolder } from '../../io/sources';
import { newQuery, openQueryEditor, openBlankMQuery, refreshQuery, refreshAll } from './queryRuntime';
import { askConfirm } from '../ask';
import { FileForm, LinkForm, ODataForm } from './GetDataMore';
import { PdfForm } from './PdfData';
import { dateStamp } from '../common';

type View = 'home' | 'rest' | 'graphql' | 'folder' | 'table' | 'file' | 'link' | 'odata' | 'pdf' | DbKind;

export function GetDataDialog({ onClose, initial }: { onClose: () => void; initial?: View }) {
  const [view, setView] = useState<View>(initial ?? 'home');
  const back = view !== 'home' && <button type="button" onClick={() => setView('home')} className="mr-1 rounded p-0.5 text-slate-500 hover:bg-slate-100" aria-label="Back"><ChevronLeft className="h-4 w-4" /></button>;
  const title = view === 'home' ? 'Get data' : view === 'rest' ? 'REST API' : view === 'graphql' ? 'GraphQL API' : view === 'folder' ? 'Combine files from a folder' : view === 'table' ? 'From a table in this workbook' : view === 'file' ? 'Data file (refreshable query)' : view === 'link' ? 'File from a link' : view === 'odata' ? 'OData feed' : view === 'pdf' ? 'Tables from a PDF' : DB_LABEL[view];
  const go = (q: SavedQuery) => { onClose(); setTimeout(() => openQueryEditor(q), 0); };
  return (
    <Modal width={view === 'home' ? 820 : 760} onClose={onClose} title={<span className="flex items-center">{back}{title}</span>}>
      {view === 'home' && <Home onPick={setView} onClose={onClose} />}
      {view === 'rest' && <RestForm onDone={go} />}
      {view === 'graphql' && <GraphqlForm onDone={go} />}
      {view === 'folder' && <FolderForm onDone={go} />}
      {view === 'table' && <TableForm onDone={go} />}
      {view === 'file' && <FileForm onDone={go} />}
      {view === 'link' && <LinkForm onDone={go} />}
      {view === 'odata' && <ODataForm onDone={go} />}
      {view === 'pdf' && <PdfForm onDone={go} onClose={onClose} />}
      {(view === 'postgres' || view === 'mysql' || view === 'sqlserver' || view === 'sqlite') && <DatabaseForm kind={view} onDone={go} />}
    </Modal>
  );
}

function Tile({ icon, label, note, onClick, badge, tone = 'blue' }: { icon: React.ReactNode; label: string; note: string; onClick: () => void; badge?: string; tone?: 'blue' | 'emerald' | 'violet' | 'amber' | 'sky' | 'slate' }) {
  const tones = { blue: 'bg-blue-50 text-blue-600', emerald: 'bg-emerald-50 text-emerald-600', violet: 'bg-violet-50 text-violet-600', amber: 'bg-amber-50 text-amber-600', sky: 'bg-sky-50 text-sky-600', slate: 'bg-slate-100 text-slate-600' };
  return (
    <button type="button" onClick={onClick} className="group flex items-start gap-3 rounded-lg border border-slate-200 bg-white p-3 text-left transition-colors hover:border-blue-300 hover:bg-blue-50/40">
      <span className={cx('flex h-9 w-9 shrink-0 items-center justify-center rounded-lg', tones[tone])}>{icon}</span>
      <span className="min-w-0">
        <span className="flex flex-wrap items-center gap-x-1.5 text-sm font-medium text-slate-800">{label}{badge && <span className="whitespace-nowrap rounded-full bg-slate-100 px-1.5 py-px text-[10px] font-medium text-slate-500">{badge}</span>}</span>
        <span className="mt-0.5 block text-xs text-slate-500">{note}</span>
      </span>
    </button>
  );
}

function Home({ onPick, onClose }: { onPick: (v: View) => void; onClose: () => void }) {
  const ui = useUi.getState();
  const desktopDb = !!dbBridge();
  const dbBadge = desktopDb ? undefined : 'Desktop app';
  const section = (label: string, children: React.ReactNode) => (
    <div><div className="mb-2 text-xs font-semibold uppercase tracking-wide text-slate-500">{label}</div><div className="grid gap-2 sm:grid-cols-2 lg:grid-cols-3">{children}</div></div>
  );
  return (
    <div className="space-y-5">
      {section('Files', <>
        <Tile icon={<FileSpreadsheet className="h-5 w-5" />} tone="emerald" label="Excel or CSV file" note="Open a workbook, CSV or text file into this workbook" onClick={() => { onClose(); void importIntoWorkbook(); }} />
        <Tile icon={<RefreshCw className="h-5 w-5" />} tone="emerald" label="Excel or CSV, cleaned and refreshable" note="Clean it with applied steps; Refresh reads the file again and repeats every step" onClick={() => onPick('file')} />
        <Tile icon={<FolderOpen className="h-5 w-5" />} tone="amber" label="Folder" note="Combine every CSV, Excel and JSON file in a folder into one table" onClick={() => onPick('folder')} />
        <Tile icon={<HardDrive className="h-5 w-5" />} tone="violet" label="Big file or Parquet" note="Query millions of rows with SQL (DuckDB), then load a summary" onClick={() => { onClose(); ui.open('bigData'); }} />
        <Tile icon={<ScanText className="h-5 w-5" />} tone="emerald" label="Image, screenshot or camera" note="Read a table from a picture with offline text recognition, review it, then load it" onClick={() => { onClose(); ui.open('excelTools', { tool: 'image' }); }} />
        <Tile icon={<FileText className="h-5 w-5" />} tone="amber" label="PDF" note="Find the tables in a PDF's text, pick one and load it or shape it first" onClick={() => onPick('pdf')} />
        <Tile icon={<FileCode2 className="h-5 w-5" />} tone="violet" label="JSON, XML, Parquet or SQLite" note="Nested JSON and XML become columns and rows; pick a table from a SQLite file" onClick={() => onPick('file')} />
      </>)}
      {section('Databases', <>
        {(['postgres', 'mysql', 'sqlserver', 'sqlite'] as DbKind[]).map(k => (
          <Tile key={k} icon={<Database className="h-5 w-5" />} tone="blue" badge={k === 'sqlite' ? undefined : dbBadge} label={DB_LABEL[k]} note={k === 'sqlite' ? 'A .db or .sqlite file on this computer' : 'Pick tables or write SQL; refresh when you choose'} onClick={() => onPick(k === 'sqlite' && !desktopDb ? 'file' : k)} />
        ))}
      </>)}
      {section('Online', <>
        <Tile icon={<Globe className="h-5 w-5" />} tone="sky" label="Web link" note="CSV or JSON link, Google Sheets, GitHub or Dropbox file" onClick={() => { onClose(); ui.open('web'); }} />
        <Tile icon={<Webhook className="h-5 w-5" />} tone="sky" label="REST API" note="JSON APIs with keys, POST bodies and automatic paging" onClick={() => onPick('rest')} />
        <Tile icon={<Braces className="h-5 w-5" />} tone="sky" label="GraphQL API" note="Run a GraphQL query and turn the result into a table" onClick={() => onPick('graphql')} />
        <Tile icon={<Link2 className="h-5 w-5" />} tone="sky" label="File from a link" note="Excel online, Google Sheets, or a CSV, JSON, XML or Parquet link, shaped before loading" onClick={() => onPick('link')} />
        <Tile icon={<Share2 className="h-5 w-5" />} tone="sky" label="OData feed" note="SharePoint lists, Dynamics, SAP and open-data feeds, every page" onClick={() => onPick('odata')} />
      </>)}
      {section('This workbook', <>
        <Tile icon={<Table2 className="h-5 w-5" />} tone="slate" label="From a table" note="Shape an existing table into a new one with applied steps" onClick={() => onPick('table')} />
        <Tile icon={<FileCode2 className="h-5 w-5" />} tone="slate" label="Blank query (M)" note="Type or paste Power Query M from Excel or Power BI in the Advanced Editor" onClick={() => { onClose(); setTimeout(() => openBlankMQuery(), 0); }} />
      </>)}
      <p className="text-xs text-slate-500">Connected data never refreshes on its own. Use Refresh or Refresh all on the Data tab when you want the latest.</p>
    </div>
  );
}

function DesktopOnly({ what }: { what: string }) {
  return (
    <div className="flex items-start gap-3 rounded-lg border border-slate-200 bg-slate-50 p-4 text-sm text-slate-700">
      <Monitor className="mt-0.5 h-5 w-5 shrink-0 text-slate-500" />
      <div>
        <div className="font-medium text-slate-900">{what} works in the MeeBI desktop app</div>
        <p className="mt-1 text-slate-600">A web page can't open database connections or read files on its own, so database connections run through the desktop app, which keeps passwords in your computer's secure password store. Queries you set up there are saved in the workbook and open here too.</p>
      </div>
    </div>
  );
}

// ── Headers editor (shared by REST and GraphQL) ───────────────────────────

export function HeadersEditor({ headers, set }: { headers: HttpHeader[]; set: (h: HttpHeader[]) => void }) {
  const upd = (i: number, p: Partial<HttpHeader>) => set(headers.map((h, k) => (k === i ? { ...h, ...p } : h)));
  return (
    <div className="space-y-1">
      {headers.map((h, i) => (
        <div key={i} className="flex items-center gap-1">
          <TextInput aria-label="Header name" placeholder="Header (e.g. Authorization)" value={h.name} onChange={e => upd(i, { name: e.target.value, secret: h.secret ?? /auth|key|token|secret/i.test(e.target.value) })} className="!w-56" />
          <TextInput aria-label="Header value" type={h.secret ? 'password' : 'text'} placeholder={h.secret ? 'Kept until MeeBI closes' : 'Value'} value={h.value} onChange={e => upd(i, { value: e.target.value })} />
          <button type="button" title={h.secret ? 'Secret: not saved in the file. Click to save it in the workbook.' : 'Saved in the workbook. Click to keep it secret.'} onClick={() => upd(i, { secret: !h.secret })} className={cx('rounded p-1.5', h.secret ? 'bg-amber-50 text-amber-600' : 'text-slate-400 hover:bg-slate-100')}><KeyRound className="h-3.5 w-3.5" /></button>
          <button type="button" aria-label="Remove header" onClick={() => set(headers.filter((_, k) => k !== i))} className="rounded p-1.5 text-slate-400 hover:text-red-600"><X className="h-3.5 w-3.5" /></button>
        </div>
      ))}
      <Btn size="sm" variant="ghost" onClick={() => set([...headers, { name: '', value: '' }])}><Plus className="h-3.5 w-3.5" />Add header</Btn>
    </div>
  );
}

function TestResult({ busy, err, count, sample }: { busy: boolean; err: string; count: number | null; sample: string }) {
  if (busy) return <div className="text-sm text-slate-500">Asking the API…</div>;
  if (err) return <div className="rounded-lg bg-red-50 p-3 text-sm text-red-700">{err}</div>;
  if (count === null) return null;
  return <div className="rounded-lg bg-emerald-50 p-3 text-sm text-emerald-800">Found {count.toLocaleString()} record{count === 1 ? '' : 's'}.{sample && <code className="mt-1 block truncate text-xs text-emerald-700">{sample}</code>}</div>;
}

function useTester() {
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState('');
  const [count, setCount] = useState<number | null>(null);
  const [sample, setSample] = useState('');
  const run = async (fn: () => Promise<unknown[]>) => {
    setBusy(true); setErr(''); setCount(null);
    try { const r = await fn(); setCount(r.length); setSample(r[0] ? JSON.stringify(r[0]).slice(0, 200) : ''); return true; }
    catch (e) { setErr((e as Error).message); return false; }
    finally { setBusy(false); }
  };
  return { busy, err, count, sample, run };
}

function nameFor(url: string) {
  try { const u = new URL(url); return (u.pathname.split('/').filter(Boolean).pop() || u.hostname.split('.').slice(-2, -1)[0] || 'API data').replace(/\.[a-z]+$/i, ''); } catch { return 'API data'; }
}

function RestForm({ onDone }: { onDone: (q: SavedQuery) => void }) {
  const [url, setUrl] = useState('');
  const [method, setMethod] = useState<'GET' | 'POST'>('GET');
  const [headers, setHeaders] = useState<HttpHeader[]>([]);
  const [body, setBody] = useState('');
  const [path, setPath] = useState('');
  const [pk, setPk] = useState<Paging['kind']>('none');
  const [param, setParam] = useState('page');
  const [sizeParam, setSizeParam] = useState('');
  const [size, setSize] = useState('100');
  const [cursorPath, setCursorPath] = useState('');
  const [maxPages, setMaxPages] = useState('50');
  const t = useTester();
  const paging = (): Paging => {
    const mp = Math.max(1, +maxPages || 50);
    switch (pk) {
      case 'page': return { kind: 'page', param: param || 'page', start: 1, ...(sizeParam ? { sizeParam, size: +size || 100 } : {}), maxPages: mp };
      case 'offset': return { kind: 'offset', param: param || 'offset', sizeParam: sizeParam || 'limit', size: +size || 100, maxPages: mp };
      case 'cursor': return { kind: 'cursor', param: param || 'cursor', cursorPath, maxPages: mp };
      case 'link': return { kind: 'link', ...(cursorPath ? { nextPath: cursorPath } : {}), maxPages: mp };
      default: return { kind: 'none' };
    }
  };
  const fullUrl = () => (/^https?:\/\//i.test(url.trim()) ? url.trim() : `https://${url.trim()}`);
  const source = (): Extract<QuerySource, { kind: 'rest' }> => ({ kind: 'rest', url: fullUrl(), method, headers: headersForSaving(fullUrl(), headers), body: method === 'POST' ? body : undefined, recordsPath: path.trim() || undefined, paging: paging() });
  const pagingHelp: Record<Paging['kind'], string> = {
    none: 'One request.', page: 'Adds ?page=1, 2, 3 … until a page comes back empty or short.', offset: 'Adds ?offset=0, 100, 200 … with a page size.',
    cursor: 'Reads the next cursor from each response and sends it back.', link: 'Follows the "next" link in each response (or the Link header).',
  };
  return (
    <div className="space-y-3">
      <div className="flex gap-2">
        <Select aria-label="Method" value={method} onChange={v => setMethod(v as 'GET' | 'POST')} options={[{ value: 'GET', label: 'GET' }, { value: 'POST', label: 'POST' }]} className="!w-24" />
        <TextInput autoFocus aria-label="API address" placeholder="https://api.example.com/v1/orders" value={url} onChange={e => setUrl(e.target.value)} />
      </div>
      <Field group label="Headers (API keys and tokens are kept secret by default)"><HeadersEditor headers={headers} set={setHeaders} /></Field>
      {method === 'POST' && <Field label="Body (JSON)"><textarea value={body} onChange={e => setBody(e.target.value)} rows={3} className="w-full rounded-md border border-slate-300 p-2 font-mono text-xs" /></Field>}
      <div className="grid gap-3 sm:grid-cols-2">
        <Field label="Path to the records (optional)" hint="For example data.items. Left empty, MeeBI finds the biggest list."><TextInput value={path} onChange={e => setPath(e.target.value)} placeholder="data.items" /></Field>
        <Field label="Paging" hint={pagingHelp[pk]}><Select value={pk} onChange={v => { setPk(v as Paging['kind']); setParam(v === 'offset' ? 'offset' : v === 'cursor' ? 'cursor' : 'page'); setSizeParam(v === 'offset' ? 'limit' : ''); }} options={[{ value: 'none', label: 'No paging' }, { value: 'page', label: 'Page numbers' }, { value: 'offset', label: 'Offset and limit' }, { value: 'cursor', label: 'Cursor' }, { value: 'link', label: 'Next link' }]} /></Field>
      </div>
      {pk !== 'none' && (
        <div className="grid gap-3 sm:grid-cols-4">
          {pk !== 'link' && <Field label="Parameter"><TextInput value={param} onChange={e => setParam(e.target.value)} /></Field>}
          {(pk === 'page' || pk === 'offset') && <Field label="Page size parameter"><TextInput value={sizeParam} placeholder={pk === 'page' ? 'optional' : 'limit'} onChange={e => setSizeParam(e.target.value)} /></Field>}
          {(pk === 'page' || pk === 'offset') && <Field label="Page size"><TextInput type="number" value={size} onChange={e => setSize(e.target.value)} /></Field>}
          {(pk === 'cursor' || pk === 'link') && <Field label={pk === 'cursor' ? 'Next cursor in response' : 'Next link in response (optional)'}><TextInput value={cursorPath} placeholder={pk === 'cursor' ? 'meta.next_cursor' : 'links.next'} onChange={e => setCursorPath(e.target.value)} /></Field>}
          <Field label="Most pages"><TextInput type="number" value={maxPages} onChange={e => setMaxPages(e.target.value)} /></Field>
        </div>
      )}
      <TestResult {...t} />
      <div className="flex justify-end gap-2">
        <Btn disabled={!url.trim() || t.busy} onClick={() => void t.run(() => fetchRestRecords(source()))}>Test</Btn>
        <Btn variant="primary" disabled={!url.trim()} onClick={() => onDone(newQuery(nameFor(fullUrl()), source()))}>Continue to query editor</Btn>
      </div>
    </div>
  );
}

function GraphqlForm({ onDone }: { onDone: (q: SavedQuery) => void }) {
  const [url, setUrl] = useState('');
  const [query, setQuery] = useState('{\n  \n}');
  const [vars, setVars] = useState('');
  const [headers, setHeaders] = useState<HttpHeader[]>([]);
  const [path, setPath] = useState('');
  const t = useTester();
  const fullUrl = () => (/^https?:\/\//i.test(url.trim()) ? url.trim() : `https://${url.trim()}`);
  const source = (): Extract<QuerySource, { kind: 'graphql' }> => ({ kind: 'graphql', url: fullUrl(), query, variables: vars.trim() || undefined, headers: headersForSaving(fullUrl(), headers), recordsPath: path.trim() || undefined });
  return (
    <div className="space-y-3">
      <TextInput autoFocus aria-label="GraphQL endpoint" placeholder="https://api.example.com/graphql" value={url} onChange={e => setUrl(e.target.value)} />
      <div className="grid gap-3 sm:grid-cols-[1fr_220px]">
        <Field label="Query"><textarea value={query} onChange={e => setQuery(e.target.value)} rows={8} spellCheck={false} className="w-full rounded-md border border-slate-300 p-2 font-mono text-xs" /></Field>
        <Field label="Variables (JSON, optional)"><textarea value={vars} onChange={e => setVars(e.target.value)} rows={8} spellCheck={false} className="w-full rounded-md border border-slate-300 p-2 font-mono text-xs" /></Field>
      </div>
      <Field group label="Headers"><HeadersEditor headers={headers} set={setHeaders} /></Field>
      <Field label="Path to the records (optional)" hint="Inside data, for example orders.nodes. Left empty, MeeBI finds the biggest list."><TextInput value={path} onChange={e => setPath(e.target.value)} /></Field>
      <TestResult {...t} />
      <div className="flex justify-end gap-2">
        <Btn disabled={!url.trim() || t.busy} onClick={() => void t.run(() => fetchGraphqlRecords(source()))}>Test</Btn>
        <Btn variant="primary" disabled={!url.trim() || !query.trim()} onClick={() => onDone(newQuery('GraphQL data', source()))}>Continue to query editor</Btn>
      </div>
    </div>
  );
}

function FolderForm({ onDone }: { onDone: (q: SavedQuery) => void }) {
  const [files, setFiles] = useState<File[]>([]);
  const [folder, setFolder] = useState('');
  const [path, setPath] = useState<string | undefined>();
  const [include, setInclude] = useState('');
  const input = useRef<HTMLInputElement>(null);
  useEffect(() => { input.current?.setAttribute('webkitdirectory', ''); }, []);
  const pick = async () => {
    const bridge = folderBridge();
    if (bridge) {
      const r = await bridge.pick();
      if (!r) return;
      setPath(r.path); setFolder(r.path.split(/[\\/]/).filter(Boolean).pop() || r.path);
      setFiles(r.files.map(f => new File([new Uint8Array(f.data)], f.name)));
      return;
    }
    const r = await pickLocalFolder();
    if (r === undefined) { input.current?.click(); return; }
    if (!r) return;
    setFiles(r.files); setFolder(r.name); setPath(undefined);
  };
  const shown = filterFolderFiles(files, include);
  const go = () => {
    rememberFolder(folder, files);
    onDone(newQuery(folder || 'Folder', { kind: 'folder', folder, files: shown.map(f => f.name), include: include.trim() || undefined, path }));
  };
  return (
    <div className="space-y-3">
      <input ref={input} type="file" multiple hidden onChange={e => { const fs = [...(e.target.files ?? [])]; setFiles(fs); setFolder(folderName(fs)); setPath(undefined); }} />
      <div className="flex items-center gap-2">
        <Btn variant="primary" onClick={() => void pick()}><FolderOpen className="h-4 w-4" />{files.length ? 'Pick another folder' : 'Pick a folder'}</Btn>
        {folder && <span className="text-sm text-slate-600">{folder}: {shown.length} of {files.length} files</span>}
      </div>
      <Field label="Only files matching (optional)" hint="For example sales_*.csv or *.xlsx"><TextInput value={include} onChange={e => setInclude(e.target.value)} placeholder="*.csv" /></Field>
      {!!shown.length && (
        <div className="max-h-56 overflow-auto rounded-lg border border-slate-200">
          {shown.map(f => <div key={f.name} className="flex justify-between border-b border-slate-100 px-3 py-1.5 text-xs last:border-0"><span className="truncate text-slate-700">{f.name}</span><span className="text-slate-400">{(f.size / 1024).toLocaleString(undefined, { maximumFractionDigits: 0 })} KB</span></div>)}
        </div>
      )}
      <p className="text-xs text-slate-500">Columns are matched by name across files, and a Source.Name column tells you which file each row came from. {folderBridge() ? 'The desktop app reads the folder again on every refresh.' : canKeepLocalFolders() ? 'Refresh reads the folder again, so new files dropped into it are combined too (the browser may ask for permission once per visit).' : 'In this browser, you pick the folder again when you refresh.'}</p>
      <div className="flex justify-end"><Btn variant="primary" disabled={!shown.length} onClick={go}>Continue to query editor</Btn></div>
    </div>
  );
}

function TableForm({ onDone }: { onDone: (q: SavedQuery) => void }) {
  const tables = useStore(s => s.wb.tables);
  const [t, setT] = useState(tables[0]?.name ?? '');
  if (!tables.length) return <p className="text-sm text-slate-600">This workbook has no tables yet. Select a range with headings and press Ctrl+T, or import a file.</p>;
  return (
    <div className="space-y-3">
      <Field label="Table"><Select value={t} onChange={setT} options={tables.map(x => ({ value: x.name, label: x.name }))} /></Field>
      <p className="text-xs text-slate-500">The result goes to a new sheet. The original table is never changed.</p>
      <div className="flex justify-end"><Btn variant="primary" disabled={!t} onClick={() => onDone(newQuery(`${t} shaped`, { kind: 'table', table: t }))}>Continue to query editor</Btn></div>
    </div>
  );
}

function DatabaseForm({ kind, onDone }: { kind: DbKind; onDone: (q: SavedQuery) => void }) {
  const bridge = dbBridge();
  const [conn, setConn] = useState<DbConnection>({ kind, host: 'localhost', port: DB_PORT[kind], database: '', user: '' });
  const [password, setPassword] = useState('');
  const [remember, setRemember] = useState(true);
  const [status, setStatus] = useState<{ busy?: boolean; err?: string; ok?: string }>({});
  const [tables, setTables] = useState<DbTableInfo[] | null>(null);
  const [find, setFind] = useState('');
  const [pick, setPick] = useState<DbTableInfo | null>(null);
  const [sql, setSql] = useState('');
  const [mode, setMode] = useState<'table' | 'sql'>('table');
  if (!bridge || !bridge.kinds.includes(kind)) return <DesktopOnly what={DB_LABEL[kind]} />;
  const upd = (p: Partial<DbConnection>) => { setConn(c => ({ ...c, ...p })); setTables(null); };
  const connect = async () => {
    setStatus({ busy: true });
    try {
      const v = await bridge.test(conn, password || undefined, remember);
      setTables(await bridge.listTables(conn, password || undefined));
      setStatus({ ok: `Connected${v.version ? ` to ${v.version}` : ''}.` });
    } catch (e) { setStatus({ err: (e as Error).message }); }
  };
  const go = async () => {
    const text = mode === 'table' && pick ? tableSql(kind, pick) : sql.trim();
    if (!text) return;
    setStatus({ busy: true });
    try {
      const r = await bridge.query(conn, `SELECT * FROM (${text}) AS q WHERE 1 = 0`, 0).catch(() => bridge.query(conn, text, 1));
      const columns = dbResultToFrame(r).headers;
      onDone(newQuery(mode === 'table' && pick ? pick.name : 'SQL query', { kind: 'database', conn, sql: text, table: mode === 'table' && pick ? `${pick.schema ? pick.schema + '.' : ''}${pick.name}` : undefined, columns }));
    } catch (e) { setStatus({ err: (e as Error).message }); }
  };
  const shown = (tables ?? []).filter(t => !find || `${t.schema ?? ''}.${t.name}`.toLowerCase().includes(find.toLowerCase()));
  return (
    <div className="space-y-3">
      {kind === 'sqlite' ? (
        <div className="flex items-end gap-2">
          <Field label="Database file"><TextInput value={conn.file ?? ''} onChange={e => upd({ file: e.target.value })} placeholder="C:\\data\\shop.db" /></Field>
          {bridge.pickFile && <Btn onClick={async () => { const f = await bridge.pickFile!(); if (f) upd({ file: f }); }}>Browse</Btn>}
        </div>
      ) : (
        <div className="grid gap-3 sm:grid-cols-[1fr_100px_1fr]">
          <Field label="Server"><TextInput value={conn.host ?? ''} onChange={e => upd({ host: e.target.value })} /></Field>
          <Field label="Port"><TextInput type="number" value={conn.port ?? ''} onChange={e => upd({ port: +e.target.value || undefined })} /></Field>
          <Field label="Database"><TextInput value={conn.database ?? ''} onChange={e => upd({ database: e.target.value })} /></Field>
          <Field label="User"><TextInput value={conn.user ?? ''} onChange={e => upd({ user: e.target.value })} autoComplete="username" placeholder={kind === 'sqlserver' ? 'Blank to sign in as you (Windows)' : undefined} /></Field>
          <Field label="Password"><TextInput type="password" value={password} onChange={e => setPassword(e.target.value)} autoComplete="current-password" /></Field>
          <div className="flex flex-col justify-end gap-1 pb-1">
            <Checkbox checked={!!conn.ssl} onChange={b => upd({ ssl: b })} label="Encrypted connection (SSL)" />
            <Checkbox checked={remember} onChange={setRemember} label="Remember password on this computer" />
          </div>
        </div>
      )}
      <div className="flex items-center gap-2">
        <Btn variant="primary" disabled={status.busy} onClick={() => void connect()}>{status.busy ? 'Connecting…' : tables ? 'Reconnect' : 'Connect'}</Btn>
        {status.busy && bridge.cancel && <Btn onClick={() => void bridge.cancel!()}>Stop</Btn>}
        {status.ok && <span className="text-sm text-emerald-700">{status.ok}</span>}
        {status.err && <span className="text-sm text-red-700">{status.err}</span>}
      </div>
      {tables && (
        <>
          <div className="flex gap-1 rounded-lg bg-slate-100 p-1 text-sm">
            {(['table', 'sql'] as const).map(m => <button type="button" key={m} onClick={() => setMode(m)} className={cx('flex-1 rounded-md px-3 py-1.5', mode === m ? 'bg-white font-medium shadow-sm' : 'text-slate-600')}>{m === 'table' ? 'Pick a table' : 'Write SQL'}</button>)}
          </div>
          {mode === 'table' ? (
            <div className="rounded-lg border border-slate-200">
              <div className="flex items-center gap-2 border-b border-slate-200 px-2 py-1.5"><Search className="h-3.5 w-3.5 text-slate-400" /><input value={find} onChange={e => setFind(e.target.value)} placeholder={`Search ${tables.length} tables and views`} className="flex-1 text-sm outline-none" /></div>
              <div className="max-h-64 overflow-auto">
                {shown.map(t => (
                  <button type="button" key={`${t.schema}.${t.name}`} onClick={() => setPick(t)} className={cx('flex w-full items-center justify-between px-3 py-1.5 text-left text-sm', pick === t ? 'bg-blue-600 text-white' : 'hover:bg-slate-50')}>
                    <span className="truncate">{t.schema ? <span className="opacity-60">{t.schema}.</span> : null}{t.name}{t.kind === 'view' && <span className="ml-1.5 text-[10px] opacity-60">view</span>}</span>
                    {t.rows !== undefined && <span className="text-xs opacity-60">{t.rows.toLocaleString()} rows</span>}
                  </button>
                ))}
              </div>
            </div>
          ) : (
            <Field label="SQL" hint="Runs on the database when you preview, load or refresh. Steps you add in the query editor are added to this query where the database can do them."><textarea value={sql} onChange={e => setSql(e.target.value)} rows={7} spellCheck={false} className="w-full rounded-md border border-slate-300 p-2 font-mono text-xs" placeholder="SELECT region, SUM(amount) AS sales FROM orders GROUP BY region" /></Field>
          )}
          <div className="flex justify-end"><Btn variant="primary" disabled={status.busy || (mode === 'table' ? !pick : !sql.trim())} onClick={() => void go()}>Continue to query editor</Btn></div>
        </>
      )}
    </div>
  );
}

// ── Queries and connections ──────────────────────────────────────────────

export function QueriesDialog({ onClose }: { onClose: () => void }) {
  const queries = useStore(s => s.wb.queries) ?? [];   // a fresh [] inside the selector re-renders forever
  const tables = useStore(s => s.wb.tables);
  const [busy, setBusy] = useState<string | null>(null);
  const run = async (id: string) => { setBusy(id); try { await refreshQuery(id); } finally { setBusy(null); } };
  return (
    <Modal width={760} onClose={onClose} title="Queries and connections"
      footer={<><Btn onClick={() => { onClose(); useUi.getState().open('getData'); }}><Plus className="h-3.5 w-3.5" />Get data</Btn><Btn variant="primary" disabled={!!busy || !queries.length} onClick={async () => { setBusy('all'); try { await refreshAll(); } finally { setBusy(null); } }}><RefreshCw className={cx('h-3.5 w-3.5', busy === 'all' && 'animate-spin')} />Refresh all</Btn></>}>
      {!queries.length ? <p className="text-sm text-slate-600">No queries yet. Use Get data to connect a folder, database, API or big file. Each query remembers its source and steps and refreshes only when you ask.</p> : (
        <ul className="divide-y divide-slate-100">
          {queries.map(q => {
            const t = tables.find(x => x.id === q.tableId);
            return (
              <li key={q.id} className="flex items-center gap-3 py-2.5">
                <Database className="h-4 w-4 shrink-0 text-blue-600" />
                <div className="min-w-0 flex-1">
                  <div className="truncate text-sm font-medium text-slate-800">{q.name}{t && t.name !== q.name && <span className="ml-1.5 text-xs font-normal text-slate-500">into {t.name}</span>}</div>
                  <div className="truncate text-xs text-slate-500">{SOURCE_LABEL[q.source.kind]}: {describeSource(q.source)} · {q.steps.length} step{q.steps.length === 1 ? '' : 's'}{q.loadedAt ? ` · ${q.rows?.toLocaleString() ?? 0} rows, refreshed ${dateStamp(q.loadedAt)}` : ' · not loaded yet'}</div>
                </div>
                <Btn size="sm" disabled={!!busy} onClick={() => void run(q.id)}><RefreshCw className={cx('h-3.5 w-3.5', busy === q.id && 'animate-spin')} />{q.loadedAt ? 'Refresh' : 'Load'}</Btn>
                <Btn size="sm" variant="ghost" onClick={() => { onClose(); setTimeout(() => openQueryEditor(q), 0); }}><Pencil className="h-3.5 w-3.5" />Edit</Btn>
                <Btn size="sm" variant="ghost" title="A copy with the same source and steps, loaded into its own table" onClick={() => { onClose(); setTimeout(() => openQueryEditor({ ...newQuery(`${q.name} copy`, q.source), steps: q.steps.map(s => ({ ...s })), incremental: q.incremental && { column: q.incremental.column } }), 0); }}><Copy className="h-3.5 w-3.5" />Duplicate</Btn>
                <button type="button" title="Delete query (the table stays)" onClick={async () => { if (await askConfirm(`Delete query ${q.name}?`, 'The table it loaded stays in the workbook. It just will not refresh any more.')) useStore.getState().deleteQuery(q.id); }} className="rounded p-1 text-slate-400 hover:text-red-600"><Trash2 className="h-4 w-4" /></button>
              </li>
            );
          })}
        </ul>
      )}
    </Modal>
  );
}

