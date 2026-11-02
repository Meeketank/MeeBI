import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Camera, CheckCircle2, ClipboardPaste, Columns, Copy, Eye, FileOutput, ImagePlus, Loader2, Plus, Rows, ScanText, Trash2, Wand2 } from 'lucide-react';
import { Btn, cx } from '../common';
import { useStore } from '../../store/store';
import { imageToTable, readWords, prepareImage, type ImageTable } from '../../io/imageOcr';
import { gapTable, lineTable, ruledTable, trimTable, type OcrTable } from '../../engine/tools/ocrTable';
import { pickHeader } from '../../io/tableHeader';
import { ToolHead } from './shared';
import { sendSheets } from './output';
import { CameraCapture } from './CameraCapture';
import type { Cell } from '../../engine/tools/tableData';
import { decimalSlips, ocrCellValue } from '../../engine/tools/ocrNumbers';

let pendingImage: Blob | null = null;
/** Hand a picture to Image to Excel before it opens (pasted into Ask, say). */
export function setPendingImage(b: Blob) { pendingImage = b; }

interface Edit { cells: string[][]; merges: OcrTable['merges']; title: string[]; doubtful: Set<string>; header: number }

const fromTable = (t: OcrTable): Edit => {
  const pick = pickHeader(t.cells.map(r => r.map(c => (c === '' ? null : c))));
  const header = Math.max(0, pick.header);
  // numbers that look like they lost their decimal point are checked by hand, like unclear words
  return { cells: t.cells.map(r => r.slice()), merges: t.merges, title: t.title, doubtful: new Set([...t.doubtful, ...decimalSlips(t.cells, header)]), header };
};

/** Characters the reader mixes up inside a column of numbers: O for 0, l or I for 1, S for 5 and so on. */
function fixNumberColumns(cells: string[][], header: number): { cells: string[][]; fixed: number } {
  let fixed = 0;
  const out = cells.map(r => r.slice());
  const width = Math.max(0, ...cells.map(r => r.length));
  for (let c = 0; c < width; c++) {
    const body = cells.slice(header + 1).map(r => r[c] ?? '').filter(Boolean);
    if (body.length < 2) continue;
    const numeric = body.filter(v => /^[\d.,%$₹€£\-+()\s]*\d[\d.,%$₹€£\-+()\s]*$/.test(v)).length;
    const nearly = body.filter(v => /^[\dOolIlSsBZ.,%$₹€£\-+()\s]+$/.test(v) && /\d/.test(v.replace(/[OolIlSsBZ]/g, ''))).length;
    if (numeric < body.length * 0.5 || nearly < body.length * 0.8) continue;
    for (let r = header + 1; r < out.length; r++) {
      const v = out[r][c];
      if (!v) continue;
      const f = v.replace(/[Oo]/g, '0').replace(/[lI|]/g, '1').replace(/[Ss]/g, '5').replace(/B/g, '8').replace(/Z/g, '2');
      if (f !== v && /^[\d.,%$₹€£\-+()\s]+$/.test(f)) { out[r][c] = f; fixed++; }
    }
  }
  return { cells: out, fixed };
}

/** A short buzz on phones that support it, so a finished job is felt as well as seen. */
const buzz = () => { try { navigator.vibrate?.(30); } catch { /* not supported */ } };

/** OCR sometimes reads a stray mark before a word as "=", "+" or "@", which a sheet would take as a formula. */
const notFormula = (t: string) => (/^[=+@]/.test(t) && !/^[=+]\s*[A-Za-z_]+\(/.test(t) ? t.replace(/^[=+@]+\s*/, '') : t);

export function ImageTool({ onOpenPaste, onDone }: { onOpenPaste?: () => void; /** called after the table went into a sheet, to close the tools */ onDone?: () => void }) {
  const started = useStore(s => s.started);
  const [file, setFile] = useState<Blob | null>(null);
  const [url, setUrl] = useState('');
  const [busy, setBusy] = useState<{ stage: string; done: number } | null>(null);
  const [error, setError] = useState('');
  const [res, setRes] = useState<ImageTable | null>(null);
  const [edit, setEdit] = useState<Edit | null>(null);
  const [camera, setCamera] = useState(false);
  const [showBoxes, setShowBoxes] = useState(false);
  const [keepMerges, setKeepMerges] = useState(true);
  const [sel, setSel] = useState<{ r: number; c: number } | null>(null);
  const [notice, setNotice] = useState('');
  const [imported, setImported] = useState(false);
  const lastLines = useRef<Awaited<ReturnType<typeof prepareImage>>['lines'] | null>(null);
  const input = useRef<HTMLInputElement>(null);
  // a second tap while a picture is being read is ignored, not queued as another read
  const working = useRef(false);
  const statusBox = useRef<HTMLDivElement>(null);
  const resultBox = useRef<HTMLDivElement>(null);
  const show = (el: HTMLElement | null) => { try { el?.scrollIntoView({ behavior: 'smooth', block: 'start' }); } catch { /* old browsers */ } };

  const load = useCallback(async (b: Blob) => {
    if (working.current) { useStore.getState().toast('Still reading the last picture. It will be ready in a moment.', 'info'); return; }
    working.current = true;
    setFile(b); setError(''); setRes(null); setEdit(null); setNotice(''); setCamera(false); setImported(false);
    setUrl(old => { if (old) URL.revokeObjectURL(old); return URL.createObjectURL(b); });
    setBusy({ stage: 'Starting', done: 0 });
    requestAnimationFrame(() => show(statusBox.current));
    try {
      const r = await imageToTable(b, p => setBusy(o => ({ stage: p.stage, done: Math.max(o?.done ?? 0, p.done) })));
      const t = fromTable(r.table);
      setRes(r);
      setEdit(t);
      if (!r.words.length) {
        setError('No text was found in this picture. Try a sharper or larger photo, or one with better light.');
        useStore.getState().toast('No text was found in this picture.', 'error');
      } else {
        const rows = Math.max(0, t.cells.length - t.header - 1);
        const cols = Math.max(1, ...t.cells.map(x => x.length));
        const notes: string[] = [];
        if (r.angle) notes.push(`The photo was turned ${Math.abs(r.angle).toFixed(1)}° to make it straight.`);
        const slips = t.doubtful.size - r.table.doubtful.length;
        if (slips > 0) notes.push(`${slips} number${slips > 1 ? 's look' : ' looks'} like ${slips > 1 ? 'they' : 'it'} lost a decimal point (the total does not add up, or ${slips > 1 ? 'they are' : 'it is'} far bigger than the rest). ${slips > 1 ? 'They are' : 'It is'} highlighted: check against the picture.`);
        // only the English reader is bundled: other scripts come back as low-scored guesses
        const odd = r.words.filter(w => (w.conf ?? 100) < 40).length;
        if (r.confidence < 55 && odd > r.words.length * 0.4) notes.push('Much of this text could not be read with confidence. Image to Excel reads English letters and digits; handwriting and other scripts (Hindi, Arabic, Chinese and so on) are not read reliably, so check every cell.');
        if (notes.length) setNotice(notes.join(' '));
        useStore.getState().toast(`Done reading: ${rows} row${rows === 1 ? '' : 's'} × ${cols} column${cols === 1 ? '' : 's'}. Check the table, then add it to a sheet.`, 'success');
        buzz();
        requestAnimationFrame(() => show(resultBox.current));
      }
    } catch (e) {
      setError(`Reading the picture failed: ${(e as Error).message || e}. If this keeps happening, reload the page and try again.`);
      useStore.getState().toast('Reading the picture failed.', 'error');
    } finally { setBusy(null); working.current = false; }
  }, []);

  useEffect(() => { if (pendingImage) { const b = pendingImage; pendingImage = null; void load(b); } }, [load]);

  // pasting a picture (Ctrl+V) anywhere in the tool
  useEffect(() => {
    const on = (e: ClipboardEvent) => {
      const item = Array.from(e.clipboardData?.items ?? []).find(i => i.type.startsWith('image/'));
      const f = item?.getAsFile();
      if (f) { e.preventDefault(); void load(f); }
    };
    document.addEventListener('paste', on);
    return () => document.removeEventListener('paste', on);
  }, [load]);
  useEffect(() => () => { if (url) URL.revokeObjectURL(url); }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const rerun = async (how: 'gaps' | 'lines' | 'grid') => {
    if (!res || working.current) return;
    working.current = true;
    setBusy({ stage: 'Rebuilding the table', done: 0.5 });
    try {
      const prep = file ? await prepareImage(file) : null;
      lastLines.current = prep?.lines ?? null;
      const words = res.words;
      const t = how === 'lines' ? lineTable(words) : how === 'grid' && prep ? ruledTable(words, prep.lines) ?? gapTable(words) ?? lineTable(words) : gapTable(words) ?? lineTable(words);
      setEdit(fromTable(trimTable(t)));
      setNotice(how === 'lines' ? 'Each line of text is now one row.' : how === 'grid' ? 'Using the lines of the table to place the cells.' : 'Columns found from the gaps between the words.');
      setImported(false);
      useStore.getState().toast('Table rebuilt.', 'success');
    } finally { setBusy(null); working.current = false; }
  };
  const rereadSparse = async () => {
    if (!file || working.current) return;
    working.current = true;
    setBusy({ stage: 'Reading again', done: 0 });
    try {
      const prep = await prepareImage(file);
      const r = await readWords(prep.canvas, '11', p => setBusy({ stage: p.stage === 'recognizing text' ? 'Reading again' : 'Starting the text reader', done: p.stage === 'recognizing text' ? 0.1 + 0.9 * p.done : 0.1 * p.done }));
      const t = trimTable(gapTable(r.words) ?? lineTable(r.words));
      setRes({ ...res!, words: r.words, text: r.text, confidence: r.confidence });
      setEdit(fromTable(t));
      setNotice('Read again as scattered text. Good for photos where the table is small or has no clear lines.');
      setImported(false);
      useStore.getState().toast('Done reading the picture again.', 'success');
    } catch (e) { setError(`${(e as Error).message}`); } finally { setBusy(null); working.current = false; }
  };

  const width = edit ? Math.max(1, ...edit.cells.map(r => r.length)) : 0;
  const setCell = (r: number, c: number, v: string) => setEdit(e => e && ({ ...e, cells: e.cells.map((row, i) => (i === r ? Object.assign(row.slice(), { [c]: v }) : row)), doubtful: new Set([...e.doubtful].filter(k => k !== `${r},${c}`)) }));
  const addRow = (at: number) => setEdit(e => e && ({ ...e, cells: [...e.cells.slice(0, at), Array(width).fill(''), ...e.cells.slice(at)], merges: e.merges.map(m => ({ ...m, r1: m.r1 >= at ? m.r1 + 1 : m.r1, r2: m.r2 >= at ? m.r2 + 1 : m.r2 })), doubtful: new Set(), header: e.header >= at ? e.header + 1 : e.header }));
  const delRow = (r: number) => setEdit(e => e && e.cells.length > 1 ? ({ ...e, cells: e.cells.filter((_, i) => i !== r), merges: e.merges.filter(m => m.r1 !== r && m.r2 !== r).map(m => ({ ...m, r1: m.r1 > r ? m.r1 - 1 : m.r1, r2: m.r2 > r ? m.r2 - 1 : m.r2 })), doubtful: new Set(), header: Math.min(Math.max(0, e.header - (e.header > r ? 1 : 0)), e.cells.length - 2) }) : e);
  const addCol = (at: number) => setEdit(e => e && ({ ...e, cells: e.cells.map(r => [...r.slice(0, at), '', ...r.slice(at)]), merges: e.merges.map(m => ({ ...m, c1: m.c1 >= at ? m.c1 + 1 : m.c1, c2: m.c2 >= at ? m.c2 + 1 : m.c2 })), doubtful: new Set() }));
  const delCol = (c: number) => setEdit(e => e && width > 1 ? ({ ...e, cells: e.cells.map(r => r.filter((_, i) => i !== c)), merges: e.merges.filter(m => m.c1 !== c && m.c2 !== c).map(m => ({ ...m, c1: m.c1 > c ? m.c1 - 1 : m.c1, c2: m.c2 > c ? m.c2 - 1 : m.c2 })), doubtful: new Set() }) : e);
  const mergeDown = (r: number) => setEdit(e => e && r + 1 < e.cells.length ? ({ ...e, cells: e.cells.filter((_, i) => i !== r + 1).map((row, i) => (i === r ? row.map((v, c) => [v, e.cells[r + 1][c]].filter(Boolean).join(' ')) : row)), doubtful: new Set(), merges: [] }) : e);
  const mergeRight = (r: number, c: number) => setEdit(e => e && c + 1 < width ? ({ ...e, cells: e.cells.map((row, i) => (i === r ? [...row.slice(0, c), [row[c], row[c + 1]].filter(Boolean).join(' '), ...row.slice(c + 2), ''] : row)), doubtful: new Set() }) : e);
  const splitCol = (c: number) => setEdit(e => {
    if (!e) return e;
    const cells = e.cells.map((row, r) => { const v = row[c] ?? ''; if (r <= e.header) return [...row.slice(0, c), v, '', ...row.slice(c + 1)]; const m = /^(\S+)\s+(.*)$/.exec(v); return [...row.slice(0, c), m ? m[1] : v, m ? m[2] : '', ...row.slice(c + 1)]; });
    return { ...e, cells, merges: [], doubtful: new Set() };
  });
  const trimAll = () => setEdit(e => e && ({ ...e, cells: e.cells.map(r => r.map(c => c.replace(/\s+/g, ' ').trim())) }));
  const fixNums = () => setEdit(e => { if (!e) return e; const r = fixNumberColumns(e.cells, e.header); setNotice(r.fixed ? `Fixed ${r.fixed} number${r.fixed > 1 ? 's' : ''} that had letters in them (O→0, l→1, S→5).` : 'No numbers with letters in them were found.'); return { ...e, cells: r.cells }; });

  const dataSet = () => {
    if (!edit) return null;
    const rows = edit.cells.slice(edit.header);
    const headers = (rows[0] ?? []).map((h, i) => h.trim() || `Column ${i + 1}`);
    const body = rows.slice(1).filter(r => r.some(c => c.trim())).map(r => headers.map((_, i) => { const t = notFormula((r[i] ?? '').trim()); if (!t) return null; const v = ocrCellValue(t); return (typeof v === 'number' ? v : t) as Cell; }));
    return { headers, body };
  };
  const preamble = edit ? [...edit.title, ...edit.cells.slice(0, edit.header).map(r => r.filter(Boolean).join(' · ')).filter(Boolean)] : [];
  const importIt = () => {
    const d = dataSet();
    if (!d || !edit || imported || busy) return;
    setImported(true);
    const merges = keepMerges ? edit.merges.filter(m => m.r1 >= edit.header && m.r2 >= m.r1).map(m => ({ ...m, r1: m.r1 - edit.header, r2: m.r2 - edit.header })) : [];
    const msg = sendSheets([{ ds: { name: 'From image', headers: d.headers, rows: d.body }, preamble, table: !merges.length, merges }], 'Image to Excel');
    const ok = !/^Nothing/.test(msg);
    const n = d.body.length;
    useStore.getState().toast(ok ? `Done, ${n} row${n === 1 ? '' : 's'} imported ${started ? 'as a new sheet' : 'into a new workbook'}.` : msg, ok ? 'success' : 'error');
    if (ok) { buzz(); onDone?.(); } else setImported(false);
  };
  const copyTsv = async () => { if (!edit) return; const t = edit.cells.map(r => r.join('\t')).join('\n'); try { await navigator.clipboard.writeText(t); useStore.getState().toast('Copied. Paste it into any sheet.', 'success'); } catch { useStore.getState().toast('The browser blocked copying.', 'error'); } };
  const mergeAt = useMemo(() => { const m = new Map<string, { rs: number; cs: number }>(); const hidden = new Set<string>(); edit?.merges.forEach(g => { m.set(`${g.r1},${g.c1}`, { rs: g.r2 - g.r1 + 1, cs: g.c2 - g.c1 + 1 }); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (r !== g.r1 || c !== g.c1) hidden.add(`${r},${c}`); }); return { m, hidden }; }, [edit?.merges]);
  const asking = edit ? pickHeader(edit.cells.map(r => r.map(c => (c === '' ? null : c)))) : null;
  const headerUnsure = !!edit && !!asking && !asking.sure && edit.cells.length > 2;

  return (
    <div>
      <ToolHead title="Image to Excel" text="Take a photo or screenshot of a table and get an editable spreadsheet. The text is read on this device with a bundled engine, so nothing is uploaded." />
      <div className="mb-3 flex flex-wrap items-center gap-2">
        <Btn variant="primary" disabled={!!busy} onClick={() => input.current?.click()}><ImagePlus className="h-4 w-4" />Choose a picture</Btn>
        <Btn disabled={!!busy} onClick={() => setCamera(c => !c)}><Camera className="h-4 w-4" />Use the camera</Btn>
        <Btn disabled={!!busy} onClick={async () => {
          try {
            for (const item of await navigator.clipboard.read()) { const t = item.types.find(x => x.startsWith('image/')); if (t) { void load(await item.getType(t)); return; } }
            setError('There is no picture on the clipboard. Copy a screenshot first (or press Ctrl+V here).');
          } catch { setError('The browser will not let this page read the clipboard. Press Ctrl+V here instead.'); }
        }}><ClipboardPaste className="h-4 w-4" />Paste a screenshot</Btn>
        <input ref={input} type="file" accept="image/*,.heic,.heif" className="hidden" onChange={e => { const f = e.target.files?.[0]; if (f) void load(f); e.target.value = ''; }} />
        <span className="hidden text-xs text-slate-500 sm:inline">or drop a picture here, or press Ctrl+V</span>
        {onOpenPaste && <button type="button" onClick={onOpenPaste} className="py-2 text-xs text-blue-600 hover:underline sm:py-0">Paste text instead</button>}
      </div>
      {camera && <div className="mb-3"><CameraCapture onCapture={b => void load(b)} onClose={() => setCamera(false)} /></div>}

      {!file && !camera && (
        <div
          onDragOver={e => e.preventDefault()} onDrop={e => { e.preventDefault(); const f = Array.from(e.dataTransfer.files).find(x => x.type.startsWith('image/')); if (f) void load(f); }}
          className="rounded-xl border-2 border-dashed border-slate-300 bg-slate-50 p-8 text-center text-sm text-slate-500">
          <ScanText className="mx-auto mb-2 h-8 w-8 text-slate-400" />
          Drop a screenshot or photo of a table here.
          <div className="mt-1 text-xs">Works with light or dark screenshots, tables with or without lines, merged headings, and cells that wrap onto several lines.</div>
        </div>
      )}

      {busy && (
        <div ref={statusBox} role="status" aria-live="polite" className="mb-3 scroll-mt-2 rounded-lg border border-blue-200 bg-blue-50 px-3 py-2 text-sm text-blue-900">
          <div className="flex items-center gap-2"><Loader2 className="h-4 w-4 shrink-0 animate-spin" /><span className="flex-1">{busy.stage}…</span><span className="tabular-nums text-xs font-medium">{Math.round(busy.done * 100)}%</span></div>
          <div className="mt-1 h-1.5 overflow-hidden rounded bg-blue-100"><div className="h-full bg-blue-600 transition-all" style={{ width: `${Math.round(busy.done * 100)}%` }} /></div>
          <div className="mt-1 text-[11px] text-blue-700">The first picture takes a few seconds longer while the reader loads. You will get a message when it is done.</div>
        </div>
      )}
      {error && <div role="alert" className="mb-3 rounded-md bg-red-50 px-3 py-2 text-sm text-red-700">{error}</div>}

      {file && res && edit && (
        <div className="grid gap-3 xl:grid-cols-[minmax(0,20rem)_minmax(0,1fr)]">
          {/* on a phone the editable table comes first and the picture follows it */}
          <div className="order-last space-y-2 xl:order-none">
            <div className="relative overflow-hidden rounded-lg border border-slate-200 bg-slate-100">
              <img src={showBoxes ? res.cleaned : url} alt="The picture you chose" className="block w-full" />
              {showBoxes && (
                <svg className="pointer-events-none absolute inset-0 h-full w-full" viewBox={`0 0 ${imgSize(res)} ${imgHeight(res)}`} preserveAspectRatio="none">
                  {res.words.map((w, i) => <rect key={i} x={w.x0} y={w.y0} width={w.x1 - w.x0} height={w.y1 - w.y0} fill="none" stroke={(w.conf ?? 100) < 60 ? '#f59e0b' : '#2563eb'} strokeWidth={Math.max(1, res.scale)} />)}
                </svg>
              )}
            </div>
            <label className="flex items-center gap-1.5 text-xs text-slate-600"><input type="checkbox" checked={showBoxes} onChange={e => setShowBoxes(e.target.checked)} /><Eye className="h-3.5 w-3.5" />Show what was read (cleaned picture, boxes on each word)</label>
            <div className="rounded-lg bg-slate-50 px-3 py-2 text-xs text-slate-600">
              Read {res.words.length} words, average confidence <b>{Math.round(res.confidence)}%</b>{res.confidence < 75 && <span className="text-amber-700"> (low: check the highlighted cells)</span>}.
              Found <b>{edit.cells.length}</b> rows × <b>{width}</b> columns using {res.table.mode === 'ruled' ? 'the lines of the table' : res.table.mode === 'gaps' ? 'the gaps between columns' : 'one row per line'}.
            </div>
            <div className="text-xs font-medium text-slate-600">If the columns are wrong, try:</div>
            <div className="flex flex-wrap gap-1.5">
              <Btn size="sm" disabled={!!busy} onClick={() => void rerun('gaps')}>Columns from gaps</Btn>
              <Btn size="sm" disabled={!!busy} onClick={() => void rerun('grid')}>Use the table's lines</Btn>
              <Btn size="sm" disabled={!!busy} onClick={() => void rerun('lines')}>One row per line</Btn>
              <Btn size="sm" disabled={!!busy} onClick={() => void rereadSparse()}>Read as scattered text</Btn>
            </div>
          </div>

          <div ref={resultBox} className="min-w-0 scroll-mt-2">
            <div className="mb-2 flex items-center gap-1.5 text-sm font-medium text-emerald-700 xl:hidden"><CheckCircle2 className="h-4 w-4" />Picture read. Check the table below, then add it.</div>
            {notice && <div className="mb-2 rounded-md bg-emerald-50 px-3 py-1.5 text-xs text-emerald-800">{notice}</div>}
            {headerUnsure && (
              <div role="group" aria-label="Which row is the header" className="mb-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-900">
                <b>Which row holds the column names?</b> The picture does not make it clear. Click the “Header” circle on the right row below (now: row {edit.header + 1}).
              </div>
            )}
            <div className="mb-2 flex flex-wrap items-center gap-1.5 text-xs">
              <Btn size="sm" onClick={() => addRow(sel ? sel.r + 1 : edit.cells.length)}><Plus className="h-3.5 w-3.5" /><Rows className="h-3.5 w-3.5" />Row</Btn>
              <Btn size="sm" onClick={() => addCol(sel ? sel.c + 1 : width)}><Plus className="h-3.5 w-3.5" /><Columns className="h-3.5 w-3.5" />Column</Btn>
              <Btn size="sm" disabled={!sel} onClick={() => sel && delRow(sel.r)}><Trash2 className="h-3.5 w-3.5" />Row</Btn>
              <Btn size="sm" disabled={!sel} onClick={() => sel && delCol(sel.c)}><Trash2 className="h-3.5 w-3.5" />Column</Btn>
              <Btn size="sm" disabled={!sel} onClick={() => sel && mergeDown(sel.r)} title="Join this row with the next (a cell that wrapped onto two lines)">Join with next row</Btn>
              <Btn size="sm" disabled={!sel} onClick={() => sel && mergeRight(sel.r, sel.c)} title="Join this cell with the one on its right">Join with right cell</Btn>
              <Btn size="sm" disabled={!sel} onClick={() => sel && splitCol(sel.c)} title="Split each cell of this column at its first space">Split column</Btn>
              <Btn size="sm" onClick={trimAll}>Tidy spaces</Btn>
              <Btn size="sm" onClick={fixNums}><Wand2 className="h-3.5 w-3.5" />Fix numbers (O→0, l→1)</Btn>
            </div>
            <div className="max-h-[26rem] overflow-auto rounded-lg border border-slate-200 bg-white">
              <table className="border-collapse text-xs">
                <thead><tr className="sticky top-0 z-10 bg-slate-100"><th className="w-14 px-1 py-1 text-[10px] font-medium text-slate-500">Header</th>{Array.from({ length: width }, (_, c) => <th key={c} className="min-w-[9rem] border-l border-slate-200 px-1 py-1 text-[10px] font-medium text-slate-500">{String.fromCharCode(65 + (c % 26))}</th>)}</tr></thead>
                <tbody>
                  {edit.cells.map((row, r) => (
                    <tr key={r} className={cx(r === edit.header && 'bg-blue-50', r < edit.header && 'bg-slate-50 text-slate-500')}>
                      <td className="border-t border-slate-100 px-1 text-center"><label className="flex items-center justify-center gap-1 text-[10px] text-slate-500"><input type="radio" name="hdr" checked={r === edit.header} onChange={() => setEdit({ ...edit, header: r })} aria-label={`Row ${r + 1} is the header`} />{r + 1}</label></td>
                      {Array.from({ length: width }, (_, c) => {
                        const k = `${r},${c}`;
                        if (keepMerges && mergeAt.hidden.has(k)) return null;
                        const sp = keepMerges ? mergeAt.m.get(k) : undefined;
                        return (
                          <td key={c} colSpan={sp?.cs} rowSpan={sp?.rs} className={cx('border-l border-t border-slate-100 p-0', edit.doubtful.has(k) && 'bg-amber-100', sel?.r === r && sel?.c === c && 'outline outline-2 -outline-offset-2 outline-blue-500')}>
                            <input value={row[c] ?? ''} onFocus={() => setSel({ r, c })} onChange={e => setCell(r, c, e.target.value)} aria-label={`Row ${r + 1}, column ${c + 1}`}
                              className={cx('w-full min-w-[9rem] bg-transparent px-1.5 py-1 outline-none focus:bg-white', r === edit.header && 'font-semibold', sp && 'text-center font-semibold')} />
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="mt-1 text-[11px] text-slate-500">Yellow cells were hard to read: check them against the picture. Rows above the header are written as titles above the table.</div>
            {/* stays in view at the bottom of the dialog on a phone, so the next step is always one tap away */}
            {edit.merges.length > 0 && <label className="mt-2 flex items-center gap-1.5 text-xs text-slate-600"><input type="checkbox" checked={keepMerges} onChange={e => setKeepMerges(e.target.checked)} />Keep merged headings merged</label>}
            <div className="sticky bottom-0 z-20 -mx-4 -mb-4 mt-3 flex items-center gap-2 border-t border-slate-200 bg-white/95 px-4 py-2 pb-[max(0.5rem,env(safe-area-inset-bottom))] backdrop-blur sm:static sm:m-0 sm:mt-3 sm:border-0 sm:bg-transparent sm:p-0">
              <Btn variant="primary" className="h-10 min-w-0 flex-1 sm:h-8 sm:flex-none" disabled={!!busy || imported} onClick={importIt}>{imported ? <CheckCircle2 className="h-4 w-4 shrink-0" /> : <FileOutput className="h-4 w-4 shrink-0" />}<span className="truncate">{imported ? 'Imported' : started ? 'Add to this workbook as a new sheet' : 'Open as a new workbook'}</span></Btn>
              <Btn className="h-10 sm:h-8" aria-label="Copy for pasting" onClick={() => void copyTsv()}><Copy className="h-4 w-4" /><span className="hidden sm:inline">Copy for pasting</span></Btn>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// the cleaned picture is drawn at its scaled size; the boxes use the same units
function imgSize(r: ImageTable) { return Math.max(1, ...r.words.map(w => w.x1), r.cleanedW); }
function imgHeight(r: ImageTable) { return Math.max(1, ...r.words.map(w => w.y1), r.cleanedH); }
