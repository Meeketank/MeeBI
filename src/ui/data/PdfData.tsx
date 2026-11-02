// Get data > PDF: find the tables in a PDF's text, pick one, then load it straight
// into a table or shape it in the query editor first. The file is read on this
// computer by MeeBI's own PDF text reader (io/pdfRead.ts); nothing is uploaded.

import { useRef, useState } from 'react';
import { FileUp } from 'lucide-react';
import { useStore } from '../../store/store';
import { Btn, cx } from '../common';
import type { SavedQuery } from '../../engine/queries';
import type { PdfTable } from '../../engine/pdfTables';
import { pdfTables, rememberFile } from '../../io/connectorSources';
import { newQuery, loadQuery } from './queryRuntime';

export const PDF_LIMITS = 'MeeBI reads the text a PDF draws and lines it up into rows and columns. Scanned pages (pictures of text), password-protected files, LZW-packed streams and fonts with no Unicode table cannot be read; cells that wrap onto two lines can come out as two rows, and merged or spanning cells land in one column. Check the preview before loading.';

export function PdfForm({ onDone, onClose }: { onDone: (q: SavedQuery) => void; onClose: () => void }) {
  const input = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState<File | null>(null);
  const [found, setFound] = useState<{ tables: PdfTable[]; pages: number; notes: string[] } | null>(null);
  const [pick, setPick] = useState(0);
  const [err, setErr] = useState('');
  const [busy, setBusy] = useState(false);
  const read = async (f: File) => {
    setFile(f); setErr(''); setFound(null); setPick(0); setBusy(true);
    try { setFound(pdfTables(new Uint8Array(await f.arrayBuffer()))); }
    catch (e) { setErr((e as Error).message); }
    setBusy(false);
  };
  const table = found?.tables[pick];
  const query = () => {
    const key = rememberFile(file!);
    const base = file!.name.replace(/\.pdf$/i, '');
    return newQuery(found!.tables.length > 1 ? `${base} ${table!.name}` : base, { kind: 'file', fileName: file!.name, ...(key !== file!.name ? { fileKey: key } : {}), format: 'pdf', table: table!.name });
  };
  const loadNow = async () => {
    if (!table) return;
    setBusy(true);
    try {
      const q = query();
      const out = await loadQuery(q);
      useStore.getState().toast(`Loaded ${table.name} from ${file!.name}: ${out.frame.rows.length.toLocaleString()} rows. Refresh it from Data > Queries.`, 'success');
      onClose();
    } catch (e) { setErr((e as Error).message); setBusy(false); }
  };
  return (
    <div className="space-y-3">
      <input ref={input} type="file" hidden accept=".pdf,application/pdf" onChange={e => { const f = e.target.files?.[0]; if (f) void read(f); e.target.value = ''; }} />
      <div className="flex items-center gap-2">
        <Btn variant="primary" onClick={() => input.current?.click()}><FileUp className="h-4 w-4" />{file ? 'Pick another PDF' : 'Pick a PDF'}</Btn>
        {file && <span className="truncate text-sm text-slate-600">{file.name}{found ? ` · ${found.pages} page${found.pages === 1 ? '' : 's'}` : ''}</span>}
      </div>
      {busy && <div className="text-sm text-slate-500">Reading…</div>}
      {err && <div className="rounded-lg bg-red-50 p-3 text-sm text-red-700">{err}</div>}
      {found && !found.tables.length && <div className="rounded-lg bg-amber-50 p-3 text-sm text-amber-800">No tables were found in this PDF's text.{found.notes.length ? ` ${found.notes.join(' ')}` : ''}</div>}
      {found && !!found.tables.length && (
        <div className="grid gap-3 md:grid-cols-[200px_1fr]">
          <div className="max-h-72 space-y-1 overflow-auto" role="listbox" aria-label="Tables found">
            {found.tables.map((t, i) => (
              <button key={t.name} type="button" role="option" aria-selected={i === pick} onClick={() => setPick(i)}
                className={cx('block w-full rounded-md border px-2 py-1.5 text-left text-sm', i === pick ? 'border-blue-400 bg-blue-50 text-blue-900' : 'border-slate-200 hover:bg-slate-50')}>
                <span className="font-medium">{t.name}</span>
                <span className="block text-xs text-slate-500">Page {t.page}{t.endPage > t.page ? ` to ${t.endPage}` : ''} · {t.rows.length - 1} rows × {t.rows[0].length} columns</span>
              </button>
            ))}
          </div>
          {table && (
            <div className="max-h-72 overflow-auto rounded-md border border-slate-200">
              <table className="w-full border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-100">
                  <tr>{table.rows[0].map((h, i) => <th key={i} className="border-b border-slate-200 px-2 py-1 text-left font-semibold text-slate-700">{h || `Column${i + 1}`}</th>)}</tr>
                </thead>
                <tbody>
                  {table.rows.slice(1, 40).map((r, i) => <tr key={i} className="odd:bg-white even:bg-slate-50">{r.map((c, j) => <td key={j} className="whitespace-nowrap px-2 py-0.5 text-slate-700">{c}</td>)}</tr>)}
                </tbody>
              </table>
              {table.rows.length > 41 && <div className="px-2 py-1 text-[11px] text-slate-500">First 40 of {table.rows.length - 1} rows.</div>}
            </div>
          )}
        </div>
      )}
      {!!found?.notes.length && !!found.tables.length && <p className="text-xs text-amber-700">{found.notes.join(' ')}</p>}
      <p className="text-xs text-slate-500">{PDF_LIMITS}</p>
      <div className="flex justify-end gap-2">
        <Btn disabled={!table || busy} onClick={() => onDone(query())}>Transform data</Btn>
        <Btn variant="primary" disabled={!table || busy} onClick={() => void loadNow()}>Load</Btn>
      </div>
    </div>
  );
}
