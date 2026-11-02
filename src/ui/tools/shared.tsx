import { useCallback, useEffect, useRef, useState, type ReactNode } from 'react';
import { ClipboardPaste, FileSpreadsheet, Upload, X } from 'lucide-react';
import { Btn, Select, cx } from '../common';
import { useStore } from '../../store/store';
import type { DataSet } from '../../engine/tools/tableData';
import { FILE_ACCEPT, pastedSource, readFileSource, workbookSource, type Source } from './sources';

export function useSources(opts: { includeWorkbook?: boolean } = {}) {
  const started = useStore(s => s.started);
  const [sources, setSources] = useState<Source[]>(() => (opts.includeWorkbook !== false ? [workbookSource()].filter((x): x is Source => !!x) : []));
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const addFiles = useCallback(async (files: FileList | File[]) => {
    setBusy(true); setError('');
    const added: Source[] = [];
    for (const f of Array.from(files)) {
      try { added.push(await readFileSource(f)); } catch (e) { setError(`${f.name}: ${(e as Error).message}`); }
    }
    if (added.length) {
      setSources(s => [...s, ...added]);
      // on a phone the file picker hides the page, so say clearly that the file is in
      useStore.getState().toast(added.length === 1 ? `Loaded ${added[0].name} (${added[0].sheets.length} sheet${added[0].sheets.length === 1 ? '' : 's'}).` : `Loaded ${added.length} files.`, 'success');
    }
    setBusy(false);
    return added;
  }, []);
  const addText = useCallback((text: string, html = '') => { const s = pastedSource(text, html); if (s) setSources(x => [...x, s]); else setError('Nothing that looks like a table was found in that text.'); return s; }, []);
  const remove = (id: string) => setSources(s => s.filter(x => x.id !== id));
  const refreshWorkbook = () => { const w = workbookSource(); setSources(s => [...s.filter(x => x.id !== 'this-workbook'), ...(w ? [w] : [])].sort((a, b) => (a.id === 'this-workbook' ? -1 : b.id === 'this-workbook' ? 1 : 0))); };
  return { sources, started, busy, error, addFiles, addText, remove, refreshWorkbook, setError };
}

/** Drop zone and buttons for adding files or pasted text. */
export function AddSources({ onFiles, onText, busy, multiple = true, label = 'Add files', compact }: { onFiles: (f: FileList | File[]) => void; onText?: (t: string, html?: string) => void; busy?: boolean; multiple?: boolean; label?: string; compact?: boolean }) {
  const ref = useRef<HTMLInputElement>(null);
  const [over, setOver] = useState(false);
  const [paste, setPaste] = useState(false);
  const [text, setText] = useState('');
  return (
    <div
      onDragOver={e => { e.preventDefault(); setOver(true); }} onDragLeave={() => setOver(false)}
      onDrop={e => { e.preventDefault(); setOver(false); if (e.dataTransfer.files.length) onFiles(e.dataTransfer.files); }}
      className={cx('rounded-lg border-2 border-dashed p-3 text-center text-xs', over ? 'border-blue-500 bg-blue-50' : 'border-slate-300 bg-slate-50/60')}>
      <div className="flex flex-wrap items-center justify-center gap-2">
        <Btn size="sm" onClick={() => ref.current?.click()} disabled={busy}><Upload className="h-3.5 w-3.5" />{busy ? 'Reading…' : label}</Btn>
        {onText && <Btn size="sm" onClick={() => setPaste(p => !p)}><ClipboardPaste className="h-3.5 w-3.5" />Paste a table</Btn>}
        {!compact && <span className="text-slate-500">or drop {multiple ? 'files' : 'a file'} here (Excel, CSV, JSON, XML …)</span>}
      </div>
      <input ref={ref} type="file" multiple={multiple} accept={FILE_ACCEPT} className="hidden" onChange={e => { if (e.target.files?.length) onFiles(e.target.files); e.target.value = ''; }} />
      {paste && onText && (
        <div className="mt-2 text-left">
          <textarea autoFocus value={text} onChange={e => setText(e.target.value)} placeholder="Paste cells here (Ctrl+V)" rows={4}
            onPaste={e => { const h = e.clipboardData.getData('text/html'); if (/<table\b/i.test(h)) { e.preventDefault(); onText(e.clipboardData.getData('text/plain'), h); setPaste(false); setText(''); } }}
            className="w-full rounded-md border border-slate-300 bg-white p-2 font-mono text-xs" />
          <div className="mt-1 flex justify-end gap-2"><Btn size="sm" onClick={() => setPaste(false)}>Cancel</Btn><Btn size="sm" variant="primary" disabled={!text.trim()} onClick={() => { onText(text); setPaste(false); setText(''); }}>Use this</Btn></div>
        </div>
      )}
    </div>
  );
}

export function SourceChips({ sources, onRemove }: { sources: Source[]; onRemove: (id: string) => void }) {
  return (
    <div className="flex flex-wrap gap-1.5">
      {sources.map(s => (
        <span key={s.id} className="inline-flex items-center gap-1 rounded-full border border-slate-200 bg-white px-2 py-0.5 text-xs text-slate-700">
          <FileSpreadsheet className="h-3 w-3 text-emerald-600" />{s.name}<span className="text-slate-400">· {s.sheets.length} sheet{s.sheets.length === 1 ? '' : 's'}</span>
          {s.id !== 'this-workbook' && <button type="button" aria-label={`Remove ${s.name}`} onClick={() => onRemove(s.id)} className="rounded-full p-0.5 hover:bg-slate-100"><X className="h-3 w-3" /></button>}
        </span>
      ))}
    </div>
  );
}

export interface Chosen { source: string; sheet: number }

/** Two selects: which file and which sheet. */
export function SheetSelect({ sources, value, onChange, label }: { sources: Source[]; value: Chosen; onChange: (c: Chosen) => void; label?: string }) {
  const src = sources.find(s => s.id === value.source) ?? sources[0];
  if (!src) return <div className="text-xs text-slate-500">Add a file first.</div>;
  return (
    <div className="flex flex-wrap items-center gap-2">
      {label && <span className="text-xs font-medium text-slate-600">{label}</span>}
      <Select className="min-w-[10rem]" value={src.id} onChange={v => onChange({ source: v, sheet: 0 })} options={sources.map(s => ({ value: s.id, label: s.name }))} aria-label={`${label ?? 'File'}: file`} />
      {src.sheets.length > 1 && <Select className="min-w-[8rem]" value={String(value.sheet)} onChange={v => onChange({ source: src.id, sheet: +v })} options={src.sheets.map((s, i) => ({ value: String(i), label: s.name }))} aria-label={`${label ?? 'File'}: sheet`} />}
    </div>
  );
}

export function resolve(sources: Source[], c: Chosen): DataSet | null {
  const src = sources.find(s => s.id === c.source) ?? sources[0];
  return src?.sheets[Math.min(c.sheet, (src?.sheets.length ?? 1) - 1)] ?? null;
}

/** A small preview table of a data set. */
export function MiniTable({ headers, rows, max = 8, className, highlight }: { headers: string[]; rows: unknown[][]; max?: number; className?: string; highlight?: (r: number, c: number) => boolean }) {
  return (
    <div className={cx('max-h-64 overflow-auto rounded-lg border border-slate-200 bg-white', className)}>
      <table className="w-full border-collapse text-left text-xs">
        <thead><tr className="sticky top-0 bg-slate-100 text-slate-700">{headers.map((h, i) => <th key={i} className="border-l border-slate-200 px-2 py-1 font-semibold first:border-l-0">{h}</th>)}</tr></thead>
        <tbody>
          {rows.slice(0, max).map((r, ri) => (
            <tr key={ri} className={ri % 2 ? 'bg-slate-50/70' : ''}>
              {headers.map((_, ci) => <td key={ci} className={cx('max-w-[16rem] truncate border-l border-slate-100 px-2 py-1 first:border-l-0', highlight?.(ri, ci) && 'bg-amber-100')}>{r[ci] === null || r[ci] === undefined || r[ci] === '' ? <span className="text-slate-300">·</span> : String(r[ci])}</td>)}
            </tr>
          ))}
        </tbody>
      </table>
      {rows.length > max && <div className="border-t border-slate-100 px-2 py-1 text-[11px] text-slate-500">Showing {max} of {rows.length} rows</div>}
    </div>
  );
}

export function ToolHead({ title, text, children }: { title: string; text: string; children?: ReactNode }) {
  return (
    <div className="mb-3 flex flex-wrap items-start justify-between gap-2">
      <div><h3 className="text-base font-semibold text-slate-900">{title}</h3><p className="text-xs text-slate-500">{text}</p></div>
      {children}
    </div>
  );
}

export function Stat({ label, value, tone = 'slate' }: { label: string; value: ReactNode; tone?: 'slate' | 'red' | 'amber' | 'green' | 'blue' }) {
  const t = { slate: 'bg-slate-50 text-slate-700', red: 'bg-red-50 text-red-700', amber: 'bg-amber-50 text-amber-800', green: 'bg-emerald-50 text-emerald-700', blue: 'bg-blue-50 text-blue-700' }[tone];
  return <div className={cx('rounded-lg px-3 py-2', t)}><div className="text-lg font-semibold leading-tight">{value}</div><div className="text-[11px] uppercase tracking-wide opacity-80">{label}</div></div>;
}

/** Re-read the open workbook when the tool opens (in-app). */
export function useRefreshOnFocus(fn: () => void) {
  useEffect(() => { fn(); /* eslint-disable-next-line react-hooks/exhaustive-deps */ }, []);
}
