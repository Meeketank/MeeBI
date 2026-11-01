// The query editor (like Power Query): a live preview of the data, a toolbar
// of transforms, and the Applied Steps list. Click a step to see the data as
// it was at that point; new steps go in after the selected one. Each step can
// be previewed before it is added, edited, switched off, undone, and copied
// into another query, and the preview shows column quality and what the step
// did (rows removed, cells changed, values that became blank).

import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { incrementalBlocker } from '../../engine/incremental';
import { ListOrdered, X, ArrowUp, ArrowDown, Columns, Rows, Wand2, Combine, Database, Play, Save, AlertTriangle, Zap, Code2, Sparkles, Pencil, Eye, EyeOff, Undo2, Redo2, Copy, ClipboardPaste, FolderSearch, Info } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, Select, TextInput, Field, Checkbox, Menu, MenuTrigger, cx, type MenuItem } from '../common';
import type { SavedQuery } from '../../engine/queries';
import { describeSource, SOURCE_LABEL } from '../../engine/queries';
import { describeQueryStep, FILTER_OPS, DATE_PART_LABEL, NUMBER_OP_LABEL, EXTRACT_LABEL, type Frame, type QueryStep, type FilterOp, type ColType, type TextOp, type JoinKind, type ExtractMode, type NumberOp, type DatePart } from '../../engine/pipeline';
import { profileFrame, detectTypes, stepImpact, describeImpact, blankedWarning, type ColumnProfile, type StepImpact } from '../../engine/prepProfile';
import type { Agg, Raw } from '../../engine/types';
import { AGG_LABEL } from '../../engine/model';
import { formatValue } from '../../engine/format';
import { readSource, readMSource, runSavedQuery, sourceColumns, type RunOutput } from '../../io/sources';
import { describeM, type MStepInfo } from '../../engine/mSteps';
import { AdvancedEditor } from './AdvancedEditor';
import { learn, runProgram } from '../../engine/flashfill';
import { runContext, loadQuery, safeName, locateSource } from './queryRuntime';

type FormKind = QueryStep['kind'];
interface FormState { kind: FormKind; edit?: number }
interface StepCount { rows: number; cols: number }

const PREVIEW_SHOW = 200;
const PROFILE_ROWS = 1000;
const CLIP_TAG = 'meebi-steps';

/** Steps copied in this session (also put on the clipboard as text, for pasting into another query). */
let copiedSteps: QueryStep[] | null = null;

function parseSteps(text: string): QueryStep[] | null {
  try {
    const j = JSON.parse(text) as { type?: string; steps?: unknown };
    if (j?.type !== CLIP_TAG || !Array.isArray(j.steps) || !j.steps.every(s => s && typeof (s as { kind?: unknown }).kind === 'string')) return null;
    return j.steps as QueryStep[];
  } catch { return null; }
}

/** Steps whose settings can be changed after they are added (the rest have none). */
const EDITABLE = new Set<FormKind>(['keepColumns', 'removeColumns', 'renameColumn', 'changeType', 'filterRows', 'sort', 'keepTop', 'removeTop', 'removeDuplicates', 'fillDown', 'fillUp', 'replaceValues', 'textOp',
  'splitColumn', 'mergeColumns', 'unpivot', 'unpivotOthers', 'pivot', 'groupBy', 'merge', 'append', 'addIndex', 'addConditional', 'addCustom', 'fromExamples',
  'changeTypes', 'cleanText', 'replaceBlanks', 'removeErrors', 'keepDuplicates', 'extractText', 'numberOp', 'datePart', 'duplicateColumn', 'reorderColumns', 'keepBottom', 'removeBottom', 'keepRange']);

const isLocalSource = (k: string) => k === 'file' || k === 'folder';

export function QueryEditor({ onClose, initial, startAdvanced }: { onClose: () => void; initial: SavedQuery; startAdvanced?: boolean }) {
  const [q, setQ] = useState<SavedQuery>(initial);
  const [sel, setSel] = useState(initial.steps.length);   // number of steps applied in the preview
  const [src, setSrc] = useState<Frame | null>(null);
  const [srcErr, setSrcErr] = useState('');
  const [reload, setReload] = useState(0);
  const [out, setOut] = useState<RunOutput | null>(null);
  const [running, setRunning] = useState(false);
  const [cols, setCols] = useState<string[]>([]);
  const [form, setForm] = useState<FormState | null>(null);
  const [draft, setDraft] = useState<QueryStep | null>(null);
  const [counts, setCounts] = useState<(StepCount | undefined)[]>([]);
  const [impact, setImpact] = useState<StepImpact | null>(null);
  const [quality, setQuality] = useState(true);
  const [profileAll, setProfileAll] = useState(false);
  const [loading, setLoading] = useState(false);
  const [advanced, setAdvanced] = useState(!!startAdvanced);
  const [past, setPast] = useState<QueryStep[][]>([]);
  const [future, setFuture] = useState<QueryStep[][]>([]);
  // M source: the let step being previewed (null = the end of the M)
  const [mAt, setMAt] = useState<string | null>(null);
  const [mOut, setMOut] = useState<RunOutput | null>(null);
  const tables = useStore(s => s.wb.tables);
  const tableNames = useMemo(() => tables.map(t => t.name), [tables]);
  const mInfo = useMemo((): MStepInfo[] | null => {
    if (q.source.kind !== 'm') return null;
    try { return describeM(q.source.code, tableNames); } catch { return [{ name: 'Source', english: 'M code', code: q.source.code }]; }
  }, [q.source, tableNames]);
  const sqlSource = q.source.kind === 'bigfile' || q.source.kind === 'database';
  const toast = (m: string, k: 'info' | 'success' | 'error' = 'info') => useStore.getState().toast(m, k);

  // read the source once (API calls, folders and tables); SQL sources run per preview instead
  useEffect(() => {
    if (sqlSource) return;
    let live = true;
    setSrcErr('');
    setSrc(null);
    setOut(null);
    readSource(q.source, runContext()).then(f => { if (live) setSrc(f); }).catch(e => { if (live) setSrcErr((e as Error).message); });
    return () => { live = false; };
  }, [q.source, sqlSource, reload]);

  // what the preview runs: the steps up to the highlighted one, or the step being added or edited
  const run = useMemo(() => {
    if (form && draft) {
      const at = form.edit ?? sel;
      const base = form.edit !== undefined ? q.steps[form.edit] : undefined;
      return { steps: [...q.steps.slice(0, at), { ...draft, ...(base?.off ? { off: false } : {}) }], upTo: at + 1, draft: true };
    }
    return { steps: q.steps, upTo: sel, draft: false };
  }, [form, draft, q.steps, sel]);

  const seq = useRef(0);
  useEffect(() => {
    if (!sqlSource && !src) return;
    const my = ++seq.current;
    setRunning(true);
    const t = window.setTimeout(() => {
      const found: (StepCount | undefined)[] = [];
      let at: Frame | null = null;
      let imp: StepImpact | null = null;
      const onStep = (i: number, before: Frame, after: Frame) => {
        found[i] = { rows: after.rows.length, cols: after.headers.length };
        if (i === run.upTo - 1) { at = after; imp = run.steps[i].off ? null : stepImpact(before, after, run.steps[i]); }
      };
      // SQL sources stop at the highlighted step (the rest would run in the database); others run every
      // step so each one shows its row count and a later failing step is flagged
      const upTo = sqlSource || run.draft ? run.upTo : run.steps.length;
      runSavedQuery({ ...q, steps: run.steps }, runContext(), { preview: true, upTo, cached: src ?? undefined, onStep })
        .then(r => {
          if (my !== seq.current) return;
          const frame: Frame = run.upTo === 0 ? (sqlSource ? r.frame : src!) : at ?? r.frame;
          const early = r.error && r.error.step < run.upTo;
          setOut({ ...r, frame: early ? r.frame : frame, total: sqlSource ? r.total : (early ? r.frame : frame).rows.length, truncated: sqlSource ? r.truncated : false });
          setImpact(early ? null : imp);
          if (!run.draft) setCounts(found);
        })
        .catch(e => { if (my === seq.current) { setOut({ frame: { headers: [], rows: [] }, folded: 0, error: { step: -1, message: (e as Error).message } }); setImpact(null); } })
        .finally(() => { if (my === seq.current) setRunning(false); });
    }, 120);
    return () => window.clearTimeout(t);
  }, [q, run, src, sqlSource]);

  useEffect(() => {
    if (mAt === null || q.source.kind !== 'm') { setMOut(null); return; }
    let live = true;
    readMSource(q.source.code, runContext(), mAt)
      .then(f => { if (live) setMOut({ frame: f, folded: 0 }); })
      .catch(e => { if (live) setMOut({ frame: { headers: [], rows: [] }, folded: 0, error: { step: -1, message: (e as Error).message } }); });
    return () => { live = false; };
  }, [mAt, q.source]);

  const shown = mAt !== null ? mOut : out;
  const frame = shown?.frame ?? null;
  const headers = frame?.headers ?? sourceColumns(q.source) ?? [];
  useEffect(() => { setCols(c => c.filter(x => headers.includes(x))); }, [headers.join('\u0001')]);   // eslint-disable-line react-hooks/exhaustive-deps
  const profile = useMemo(() => (frame && quality ? profileFrame(frame, profileAll ? Infinity : PROFILE_ROWS) : null), [frame, quality, profileAll]);

  // ── step list changes, with undo ──
  const setSteps = useCallback((next: QueryStep[], nextSel?: number) => {
    setPast(p => [...p.slice(-49), q.steps]);
    setFuture([]);
    setQ(x => ({ ...x, steps: next }));
    if (nextSel !== undefined) setSel(nextSel);
    setMAt(null);
  }, [q.steps]);
  const undo = () => { const prev = past[past.length - 1]; if (!prev) return; setFuture(f => [q.steps, ...f]); setPast(p => p.slice(0, -1)); setQ(x => ({ ...x, steps: prev })); setSel(s => Math.min(s, prev.length)); setForm(null); };
  const redo = () => { const next = future[0]; if (!next) return; setPast(p => [...p, q.steps]); setFuture(f => f.slice(1)); setQ(x => ({ ...x, steps: next })); setSel(s => Math.min(s, next.length)); setForm(null); };

  const addSteps = (ss: QueryStep[]) => { if (!ss.length) return; setSteps([...q.steps.slice(0, sel), ...ss, ...q.steps.slice(sel)], sel + ss.length); setForm(null); setDraft(null); };
  const addStep = (s: QueryStep) => {
    if (form?.edit !== undefined) {
      const i = form.edit;
      const keepOff = q.steps[i]?.off;
      setSteps(q.steps.map((x, k) => (k === i ? { ...s, ...(keepOff ? { off: true } : {}) } : x)), i + 1);
      setForm(null); setDraft(null);
      return;
    }
    addSteps([s]);
  };
  const removeStep = (i: number) => setSteps(q.steps.filter((_, k) => k !== i), sel > i ? sel - 1 : sel);
  const moveStep = (i: number, d: -1 | 1) => { const s = [...q.steps]; const j = i + d; if (j < 0 || j >= s.length) return; [s[i], s[j]] = [s[j], s[i]]; setSteps(s); };
  const toggleStep = (i: number) => setSteps(q.steps.map((x, k) => (k === i ? { ...x, off: !x.off } : x)));
  const openForm = (kind: FormKind, edit?: number) => { setDraft(null); setForm({ kind, edit }); if (edit !== undefined) { setSel(edit + 1); setMAt(null); } };

  const copySteps = async () => {
    const ss = q.steps.filter(s => !s.off);
    if (!ss.length) { toast('There are no steps to copy yet.'); return; }
    copiedSteps = ss;
    try { await navigator.clipboard.writeText(JSON.stringify({ type: CLIP_TAG, steps: ss })); } catch { /* the in-app copy still works */ }
    toast(`Copied ${ss.length} step${ss.length === 1 ? '' : 's'}. Open another query and choose Paste steps to repeat them there.`, 'success');
  };
  const pasteSteps = async () => {
    let ss: QueryStep[] | null = null;
    try { ss = parseSteps(await navigator.clipboard.readText()); } catch { /* no clipboard access: use the in-app copy */ }
    ss ??= copiedSteps;
    if (!ss?.length) { toast('Copy steps from a query first, then paste them here.'); return; }
    addSteps(ss.map(s => ({ ...s })));
    toast(`Pasted ${ss.length} step${ss.length === 1 ? '' : 's'}. A step that names a column this data doesn't have is marked so you can fix it.`, 'success');
  };

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      const el = e.target as HTMLElement | null;
      if (el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.tagName === 'SELECT' || el.isContentEditable)) return;
      if (!(e.ctrlKey || e.metaKey) || advanced) return;
      const k = e.key.toLowerCase();
      if (k === 'z' && !e.shiftKey) { e.preventDefault(); undo(); }
      else if (k === 'y' || (k === 'z' && e.shiftKey)) { e.preventDefault(); redo(); }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  });

  // ── one-click cleaning ──
  const textColumns = () => (profile ?? (frame ? profileFrame(frame, PROFILE_ROWS) : [])).filter(p => p.kind === 'text' || p.kind === 'mixed').map(p => p.name);
  const order = () => runContext().dateOrder;
  const detect = (): QueryStep | null => {
    if (!frame) return null;
    const s = detectTypes(frame, order()).filter(x => !cols.length || cols.includes(x.column));
    return s.length ? { kind: 'changeTypes', columns: s.map(x => ({ column: x.column, to: x.to })) } : null;
  };
  const tidy = (): QueryStep | null => {
    if (!frame) return null;
    const p = profile ?? profileFrame(frame, PROFILE_ROWS);
    const pick = cols.length ? cols : p.filter(c => c.untidyText > 0).map(c => c.name);
    return pick.length ? { kind: 'cleanText', columns: pick } : null;
  };
  const suggested = (): QueryStep[] => {
    if (!frame) return [];
    const p = profile ?? profileFrame(frame, PROFILE_ROWS);
    const out: QueryStep[] = [];
    const t = tidy(); if (t) out.push(t);
    const d = detectTypes(frame, order()); if (d.length) out.push({ kind: 'changeTypes', columns: d.map(x => ({ column: x.column, to: x.to })) });
    if (p.some(c => c.kind === 'empty')) out.push({ kind: 'removeEmptyColumns' });
    if (frame.rows.some(r => r.every(v => v === null || (typeof v === 'string' && v.trim() === '')))) out.push({ kind: 'removeBlankRows' });
    return out;
  };
  const addOrSay = (s: QueryStep | null, none: string) => (s ? addSteps([s]) : toast(none));

  const quick = (s: QueryStep) => addSteps([s]);
  const one = cols[0];
  const selLabel = (n: number) => (n === 1 ? one : `${n} columns`);
  const menus: { label: string; icon: React.ReactNode; items: MenuItem[] }[] = [
    { label: 'Clean', icon: <Sparkles className="h-4 w-4" />, items: [
      { label: 'Suggested cleaning steps', onClick: () => { const ss = suggested(); if (ss.length) { addSteps(ss); toast(`Added ${ss.length} cleaning step${ss.length === 1 ? '' : 's'}. Each one is in Applied steps, where you can check, edit, switch off or remove it.`, 'success'); } else toast('This data already looks clean: no untidy text, text-typed numbers or dates, empty columns or blank rows.'); } },
      { divider: true },
      { label: cols.length ? `Detect data types of ${selLabel(cols.length)}` : 'Detect data types', onClick: () => addOrSay(detect(), 'Every column already has the type its values fit. Codes with leading zeros stay text.') },
      { label: cols.length ? `Trim and clean ${selLabel(cols.length)}` : 'Trim and clean untidy text', onClick: () => addOrSay(tidy() ?? (textColumns().length ? { kind: 'cleanText', columns: textColumns() } : null), 'There is no text to clean.') },
      { label: 'Replace blanks with a value', onClick: () => openForm('replaceBlanks') },
      { divider: true },
      { label: 'Remove empty columns', onClick: () => quick({ kind: 'removeEmptyColumns' }) },
      { label: 'Remove blank rows', onClick: () => quick({ kind: 'removeBlankRows' }) },
      { label: cols.length ? `Remove rows with errors in ${selLabel(cols.length)}` : 'Remove rows with errors', onClick: () => quick({ kind: 'removeErrors', ...(cols.length ? { columns: cols } : {}) }) },
      { label: cols.length ? `Remove duplicates by ${selLabel(cols.length)}` : 'Remove duplicate rows', onClick: () => quick({ kind: 'removeDuplicates', ...(cols.length ? { columns: cols } : {}) }) },
      { label: cols.length ? `Keep only duplicates by ${selLabel(cols.length)}` : 'Keep only duplicate rows', onClick: () => quick({ kind: 'keepDuplicates', ...(cols.length ? { columns: cols } : {}) }) },
    ] },
    { label: 'Columns', icon: <Columns className="h-4 w-4" />, items: [
      { label: 'Choose columns to keep', onClick: () => openForm('keepColumns') },
      { label: cols.length ? `Remove ${selLabel(cols.length)}` : 'Remove columns', onClick: () => (cols.length ? quick({ kind: 'removeColumns', columns: cols }) : openForm('removeColumns')) },
      { label: 'Rename column', onClick: () => openForm('renameColumn') },
      { label: 'Change type', onClick: () => openForm('changeType') },
      { label: cols.length ? `Move ${selLabel(cols.length)} to the front` : 'Move columns to the front', onClick: () => (cols.length ? quick({ kind: 'reorderColumns', columns: cols }) : openForm('reorderColumns')) },
      { label: 'Duplicate column', onClick: () => (cols.length === 1 ? quick({ kind: 'duplicateColumn', column: one }) : openForm('duplicateColumn')) },
      { divider: true },
      { label: 'Split column', onClick: () => openForm('splitColumn') },
      { label: 'Merge columns', onClick: () => openForm('mergeColumns') },
      { label: 'Extract text', onClick: () => openForm('extractText') },
      { divider: true },
      { label: 'Add index column', onClick: () => quick({ kind: 'addIndex', name: 'Index', start: 1 }) },
      { label: 'Add conditional column', onClick: () => openForm('addConditional') },
      { label: 'Add custom column', onClick: () => openForm('addCustom') },
      { label: 'Add column from examples', onClick: () => openForm('fromExamples') },
      { label: 'Add date part (year, month, weekday…)', onClick: () => openForm('datePart') },
    ] },
    { label: 'Rows', icon: <Rows className="h-4 w-4" />, items: [
      { label: 'Filter rows', onClick: () => openForm('filterRows') },
      { label: 'Sort', onClick: () => openForm('sort') },
      { divider: true },
      { label: 'Keep top rows', onClick: () => openForm('keepTop') },
      { label: 'Keep bottom rows', onClick: () => openForm('keepBottom') },
      { label: 'Keep a range of rows', onClick: () => openForm('keepRange') },
      { label: 'Remove top rows', onClick: () => openForm('removeTop') },
      { label: 'Remove bottom rows', onClick: () => openForm('removeBottom') },
      { divider: true },
      { label: 'Use first row as headers', onClick: () => quick({ kind: 'promoteHeaders' }) },
      { label: 'Reverse rows', onClick: () => quick({ kind: 'reverseRows' }) },
    ] },
    { label: 'Transform', icon: <Wand2 className="h-4 w-4" />, items: [
      { label: 'Fill down', onClick: () => (cols.length ? quick({ kind: 'fillDown', columns: cols }) : openForm('fillDown')) },
      { label: 'Fill up', onClick: () => (cols.length ? quick({ kind: 'fillUp', columns: cols }) : openForm('fillUp')) },
      { label: 'Replace values', onClick: () => openForm('replaceValues') },
      { label: 'Trim, clean or change case', onClick: () => openForm('textOp') },
      { label: 'Round or calculate numbers', onClick: () => openForm('numberOp') },
      { divider: true },
      { label: cols.length ? `Unpivot ${selLabel(cols.length)}` : 'Unpivot columns', onClick: () => (cols.length ? quick({ kind: 'unpivot', columns: cols }) : openForm('unpivot')) },
      { label: 'Unpivot other columns', onClick: () => (cols.length ? quick({ kind: 'unpivotOthers', keep: cols }) : openForm('unpivotOthers')) },
      { label: 'Pivot column', onClick: () => openForm('pivot') },
      { label: 'Group by', onClick: () => openForm('groupBy') },
      { label: 'Transpose', onClick: () => quick({ kind: 'transpose' }) },
    ] },
    { label: 'Combine', icon: <Combine className="h-4 w-4" />, items: [
      { label: 'Merge with a table (join)', onClick: () => openForm('merge') },
      { label: 'Append tables', onClick: () => openForm('append') },
    ] },
  ];

  const save = () => { const name = safeName(q.name); const next = { ...q, name }; useStore.getState().saveQuery(next); return next; };
  const load = async () => {
    setLoading(true);
    try {
      const next = save();
      const r = await loadQuery(next);
      const s = useStore.getState();
      s.toast(`Loaded ${r.frame.rows.length.toLocaleString()} rows into ${next.name}.${r.folded ? ` ${r.folded} step${r.folded > 1 ? 's' : ''} ran inside the source.` : ''}${r.note ? ` ${r.note}` : ''} It refreshes only when you click Refresh.`, r.note ? 'info' : 'success');
      s.setView('sheet');
      onClose();
    } catch (e) { useStore.getState().toast((e as Error).message, 'error'); }
    finally { setLoading(false); }
  };
  const locate = async () => {
    try {
      const next = await locateSource(q.source);
      if (!next) return;
      setQ(x => ({ ...x, source: next }));
      setReload(n => n + 1);
    } catch (e) { toast((e as Error).message, 'error'); }
  };

  const stepErr = out?.error;
  const shownErr = shown?.error;
  const editing = form?.edit !== undefined ? q.steps[form.edit] : undefined;
  const impactAt = run.draft ? run.upTo - 1 : sel - 1;
  const impactStep = run.steps[impactAt];
  const warn = impact ? blankedWarning(impact) : null;
  const showErr = shownErr && (shownErr.step < 0 || mAt !== null || shownErr.step < run.upTo);
  return (
    <Modal width={1240} onClose={onClose}
      title={<span className="flex items-center gap-2"><Database className="h-4 w-4 text-blue-600" />Query editor</span>}
      footer={<>
        <span className="mr-auto flex items-center gap-3 self-center text-xs text-slate-500">
          {frame && <span>{(out?.total ?? frame.rows.length).toLocaleString()} rows{out?.truncated ? ` (preview of the first ${frame.rows.length.toLocaleString()})` : ''}, {frame.headers.length} columns</span>}
          {!!out?.folded && <span className="inline-flex items-center gap-1 rounded-full bg-emerald-50 px-2 py-0.5 font-medium text-emerald-700" title="These steps run inside the database or DuckDB, so only the result travels"><Zap className="h-3 w-3" />{out.folded} step{out.folded > 1 ? 's' : ''} run in the source</span>}
          {running && <span>Updating preview…</span>}
        </span>
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn onClick={() => { save(); toast(`Saved query ${safeName(q.name)}.`, 'success'); onClose(); }}><Save className="h-3.5 w-3.5" />Save</Btn>
        <Btn variant="primary" disabled={loading || !!stepErr} onClick={load}><Play className="h-3.5 w-3.5" />{loading ? 'Loading…' : q.tableId ? 'Save and refresh table' : 'Load to a new sheet'}</Btn>
      </>}>
      <div className="mb-3 flex flex-wrap items-center gap-2">
        <TextInput aria-label="Query name" value={q.name} onChange={e => setQ(x => ({ ...x, name: e.target.value }))} className="!w-56 font-medium" />
        <span className="truncate text-xs text-slate-500" title={describeSource(q.source)}>{SOURCE_LABEL[q.source.kind]}: {describeSource(q.source)}</span>
        {isLocalSource(q.source.kind) && <button type="button" onClick={() => void locate()} className="inline-flex items-center gap-1 text-xs text-blue-700 hover:underline" title="Point this query at the file or folder again; the steps stay"><FolderSearch className="h-3.5 w-3.5" />{q.source.kind === 'file' ? 'Locate file' : 'Locate folder'}</button>}
        <label className="flex items-center gap-1 text-xs text-slate-600" title="On refresh, only rows past the highest value of this date or ID column are read, and they are added to the table">Incremental refresh
          <select aria-label="Incremental refresh column" value={q.incremental?.column ?? ''} onChange={e => setQ(x => ({ ...x, incremental: e.target.value ? { column: e.target.value } : undefined }))} className="h-7 rounded border border-slate-300 bg-white px-1 text-xs">
            <option value="">Off</option>{headers.map(h => <option key={h} value={h}>{h}</option>)}
          </select>
        </label>
        {q.incremental && incrementalBlocker(q.steps) && <span className="text-xs text-amber-700">{incrementalBlocker(q.steps)} Refresh reads everything.</span>}
        <div className="flex-1" />
        {!advanced && menus.map(m => <Menu key={m.label} items={m.items} trigger={open => <MenuTrigger label={m.label} icon={m.icon} open={open} className="h-8 rounded-md border border-slate-300 bg-white px-2.5 text-sm shadow-sm" />} />)}
        {!advanced && <button type="button" onClick={() => { setForm(null); setAdvanced(true); }} title="See, edit or paste the query as Power Query M" className="flex h-8 items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 text-sm shadow-sm hover:bg-slate-50"><Code2 className="h-4 w-4" />Advanced Editor</button>}
      </div>
      {advanced && <AdvancedEditor query={q} tables={tableNames} onCancel={() => setAdvanced(false)} onDone={(next, note) => { setSteps(next.steps, next.steps.length); setQ(next); setAdvanced(false); toast(note); }} />}
      {!advanced && form && <StepForm key={`${form.kind}-${form.edit ?? 'new'}`} kind={form.kind} initial={editing} headers={headers} sample={frame?.rows.slice(0, 10)} selected={cols} tables={tableNames} onDraft={setDraft} onAdd={addStep} onCancel={() => { setForm(null); setDraft(null); }} />}
      {!advanced && <div className="grid min-h-[420px] gap-3 lg:grid-cols-[1fr_300px]">
        <div className="min-w-0">
          {mAt === null && srcErr ? <Problem text={srcErr} action={isLocalSource(q.source.kind) ? { label: q.source.kind === 'file' ? 'Locate file' : 'Locate folder', onClick: () => void locate() } : undefined} />
            : showErr ? <Problem text={shownErr!.step >= 0 ? `Step ${shownErr!.step + 1 + (mInfo?.length ?? 0)} (${describeQueryStep(run.steps[shownErr!.step])}) can't run: ${shownErr!.message}` : shownErr!.message} /> : null}
          {mAt === null && impactStep && impact && !showErr && (
            <div className={cx('mb-2 rounded-lg px-2.5 py-1.5 text-xs', run.draft ? 'border border-blue-200 bg-blue-50 text-blue-900' : 'bg-slate-50 text-slate-600')}>
              <span className="font-semibold">{run.draft ? (form?.edit !== undefined ? 'Preview of your change: ' : 'Preview before adding: ') : `Step ${impactAt + 1 + (mInfo?.length ?? 0)}: `}</span>
              {describeQueryStep(impactStep)} · {describeImpact(impact)}
              {warn && <span className="mt-1 flex items-start gap-1 text-amber-800"><AlertTriangle className="mt-px h-3.5 w-3.5 shrink-0" />{warn}</span>}
            </div>
          )}
          <Preview frame={frame} profile={profile} selected={cols} onToggle={(h, add) => setCols(c => (add ? (c.includes(h) ? c.filter(x => x !== h) : [...c, h]) : c.length === 1 && c[0] === h ? [] : [h]))} />
          <div className="mt-1.5 flex flex-wrap items-center gap-x-3 text-[11px] text-slate-500">
            <span className="mr-auto">Click a column heading to select it (Ctrl or Shift for more), then pick a transform. Steps go in after the highlighted step.</span>
            <Checkbox className="!mr-0 !text-[11px] !text-slate-500" checked={quality} onChange={setQuality} label="Column quality" />
            {quality && <Checkbox className="!mr-0 !text-[11px] !text-slate-500" checked={profileAll} onChange={setProfileAll} label={`Profile all rows (not just the first ${PROFILE_ROWS.toLocaleString()})`} />}
          </div>
        </div>
        <div className="rounded-lg border border-slate-200 bg-slate-50/60 p-2">
          <div className="mb-1 flex items-center gap-1 px-1 text-xs font-semibold uppercase tracking-wide text-slate-500">
            <ListOrdered className="h-3.5 w-3.5" /><span className="mr-auto">Applied steps</span>
            <IconBtn title="Undo (Ctrl+Z)" disabled={!past.length} onClick={undo}><Undo2 className="h-3.5 w-3.5" /></IconBtn>
            <IconBtn title="Redo (Ctrl+Y)" disabled={!future.length} onClick={redo}><Redo2 className="h-3.5 w-3.5" /></IconBtn>
            <IconBtn title="Copy these steps, to repeat them in another query" disabled={!q.steps.length} onClick={() => void copySteps()}><Copy className="h-3.5 w-3.5" /></IconBtn>
            <IconBtn title="Paste steps copied from another query, after the highlighted step" onClick={() => void pasteSteps()}><ClipboardPaste className="h-3.5 w-3.5" /></IconBtn>
          </div>
          <ol className="space-y-0.5 text-sm">
            {mInfo
              ? mInfo.map((b, i) => {
                const last = i === mInfo.length - 1;
                return <StepRow key={`m${i}`} n={i + 1} badge="M" label={b.english} title={`${b.name} = ${b.code}`} active={last ? mAt === null && sel === 0 && !form : mAt === b.name} failed={last && !!srcErr}
                  onClick={() => { setForm(null); setSel(0); setMAt(last ? null : b.name); }} />;
              })
              : <StepRow n={0} label={`Source: ${SOURCE_LABEL[q.source.kind]}`} count={src ? { rows: src.rows.length, cols: src.headers.length } : undefined} active={sel === 0 && !form} onClick={() => { setForm(null); setSel(0); }} />}
            {q.steps.map((s, i) => (
              <StepRow key={i} n={i + 1 + (mInfo?.length ?? 0)} label={describeQueryStep(s)} off={s.off} count={counts[i]} active={mAt === null && (form?.edit !== undefined ? form.edit === i : !form && sel === i + 1)} failed={stepErr?.step === i} pushed={!!out && i < out.folded}
                onClick={() => { setForm(null); setDraft(null); setMAt(null); setSel(i + 1); }} onRemove={() => removeStep(i)} onToggle={() => toggleStep(i)} onEdit={EDITABLE.has(s.kind) ? () => openForm(s.kind, i) : undefined}
                onUp={i > 0 ? () => moveStep(i, -1) : undefined} onDown={i < q.steps.length - 1 ? () => moveStep(i, 1) : undefined} />
            ))}
          </ol>
          {mInfo && <p className="px-1 pt-2 text-[11px] text-slate-500">Steps marked M run as Power Query M. Open the Advanced Editor to change them.</p>}
          {!q.steps.length && !mInfo && <p className="px-1 pt-2 text-xs text-slate-500">No steps yet. Every change you make is recorded here and repeated on each refresh. Try Clean, then Suggested cleaning steps.</p>}
          {!!q.steps.length && <p className="flex items-start gap-1 px-1 pt-2 text-[11px] text-slate-500"><Info className="mt-px h-3 w-3 shrink-0" />Refresh repeats these steps on the latest data. Pencil edits a step, the eye switches it off without deleting it.</p>}
        </div>
      </div>}
    </Modal>
  );
}

function IconBtn({ title, disabled, onClick, children }: { title: string; disabled?: boolean; onClick: () => void; children: React.ReactNode }) {
  return <button type="button" title={title} aria-label={title} disabled={disabled} onClick={onClick} className="rounded p-1 normal-case text-slate-500 hover:bg-white hover:text-slate-800 disabled:opacity-30">{children}</button>;
}

function Problem({ text, action }: { text: string; action?: { label: string; onClick: () => void } }) {
  return (
    <div className="mb-2 flex items-start gap-2 rounded-lg bg-amber-50 p-2.5 text-sm text-amber-800">
      <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" /><span className="flex-1">{text}</span>
      {action && <Btn size="sm" onClick={action.onClick}><FolderSearch className="h-3.5 w-3.5" />{action.label}</Btn>}
    </div>
  );
}

function StepRow({ n, label, title, badge, active, failed, pushed, off, count, onClick, onRemove, onUp, onDown, onEdit, onToggle }: { n: number; label: string; title?: string; badge?: string; active: boolean; failed?: boolean; pushed?: boolean; off?: boolean; count?: StepCount; onClick: () => void; onRemove?: () => void; onUp?: () => void; onDown?: () => void; onEdit?: () => void; onToggle?: () => void }) {
  return (
    <li className={cx('group flex items-start gap-1.5 rounded-md px-1.5 py-1', active ? 'bg-blue-600 text-white' : 'hover:bg-white')}>
      <button type="button" onClick={onClick} className="flex min-w-0 flex-1 items-start gap-1.5 text-left leading-5">
        <span className={cx('flex h-5 w-5 shrink-0 items-center justify-center rounded-full text-[10px] font-semibold', active ? 'bg-white/20' : failed ? 'bg-amber-100 text-amber-700' : 'bg-slate-200 text-slate-600')}>{n}</span>
        <span className="min-w-0">
          <span className={cx('line-clamp-2 break-words', off && 'line-through opacity-60')} title={title ?? label}>{label}</span>
          {(count || off) && <span className={cx('block text-[10px] leading-4', active ? 'text-white/80' : 'text-slate-400')}>{off ? 'Switched off' : `${count!.rows.toLocaleString()} rows · ${count!.cols} columns`}</span>}
        </span>
        {badge && <span className={cx('shrink-0 rounded px-1 text-[9px] font-semibold leading-4', active ? 'bg-white/20' : 'bg-violet-100 text-violet-700')}>{badge}</span>}
        {pushed && <span title="Runs inside the source"><Zap className={cx('h-3 w-3 shrink-0', active ? 'text-white' : 'text-emerald-600')} /></span>}
      </button>
      {onRemove && (
        <span className={cx('flex shrink-0 items-center opacity-0 focus-within:opacity-100 group-hover:opacity-100', active && 'opacity-100')}>
          {onEdit && <button type="button" title="Edit this step" aria-label="Edit this step" onClick={onEdit} className="rounded p-0.5 hover:bg-black/10"><Pencil className="h-3 w-3" /></button>}
          {onToggle && <button type="button" title={off ? 'Switch this step back on' : 'Switch this step off (keeps it in the list)'} aria-label={off ? 'Switch step on' : 'Switch step off'} onClick={onToggle} className="rounded p-0.5 hover:bg-black/10">{off ? <EyeOff className="h-3 w-3" /> : <Eye className="h-3 w-3" />}</button>}
          {onUp && <button type="button" title="Move up" aria-label="Move step up" onClick={onUp} className="rounded p-0.5 hover:bg-black/10"><ArrowUp className="h-3 w-3" /></button>}
          {onDown && <button type="button" title="Move down" aria-label="Move step down" onClick={onDown} className="rounded p-0.5 hover:bg-black/10"><ArrowDown className="h-3 w-3" /></button>}
          <button type="button" title="Remove this step" aria-label="Remove this step" onClick={onRemove} className="rounded p-0.5 hover:bg-black/10"><X className="h-3.5 w-3.5" /></button>
        </span>
      )}
    </li>
  );
}

function colKind(f: Frame, i: number): 'date' | 'number' | 'text' | 'mixed' {
  if (f.formats?.[i] && /[dmy]{2}/i.test(f.formats[i]!)) return 'date';
  let num = 0, txt = 0;
  for (let r = 0; r < Math.min(f.rows.length, 200); r++) { const v = f.rows[r][i]; if (typeof v === 'number') num++; else if (v !== null && v !== '') txt++; }
  return num && txt ? 'mixed' : num ? 'number' : 'text';
}

const KIND_BADGE = { date: 'Date', number: '123', text: 'ABC', mixed: 'ABC 123' };

function cellText(v: Raw, fmt?: string): string {
  if (v === null) return '';
  if (typeof v === 'number') return fmt ? formatValue(v, fmt).text : String(Math.round(v * 1e6) / 1e6);
  return String(v);
}

const pct = (n: number, of: number) => (of ? `${Math.round((n / of) * 1000) / 10}%` : '0%');

function QualityBar({ p }: { p: ColumnProfile }) {
  const tip = [
    `Valid ${p.valid.toLocaleString()} (${pct(p.valid, p.count)})`, `Error ${p.errors.toLocaleString()} (${pct(p.errors, p.count)})`, `Empty ${p.empty.toLocaleString()} (${pct(p.empty, p.count)})`,
    `${p.distinct.toLocaleString()} distinct, ${p.unique.toLocaleString()} unique`,
    p.min !== undefined ? `Min ${p.min} · Max ${p.max}` : '',
    p.numericText ? `${p.numericText.toLocaleString()} text values look like numbers or dates: Clean > Detect data types` : '',
    p.untidyText ? `${p.untidyText.toLocaleString()} values have extra spaces or hidden characters: Clean > Trim and clean` : '',
    p.top.length ? `Most common: ${p.top.slice(0, 3).map(t => `${t.value || '(blank)'} (${t.count})`).join(', ')}` : '',
  ].filter(Boolean).join('\n');
  const w = (n: number) => `${p.count ? (n / p.count) * 100 : 0}%`;
  return (
    <div className="mt-1 font-normal" title={tip}>
      <div className="flex h-1 overflow-hidden rounded-full bg-slate-200">
        <div className="bg-emerald-500" style={{ width: w(p.valid) }} /><div className="bg-red-500" style={{ width: w(p.errors) }} />
      </div>
      <div className="mt-0.5 flex gap-1.5 text-[10px] text-slate-500">
        <span>{pct(p.valid, p.count)} valid</span>
        {!!p.errors && <span className="text-red-600">{pct(p.errors, p.count)} error</span>}
        {!!p.empty && <span>{pct(p.empty, p.count)} empty</span>}
        <span>{p.distinct.toLocaleString()} distinct</span>
        {(!!p.numericText || !!p.untidyText) && <span className="text-amber-600" aria-label="Needs cleaning">●</span>}
      </div>
    </div>
  );
}

function Preview({ frame, profile, selected, onToggle }: { frame: Frame | null; profile: ColumnProfile[] | null; selected: string[]; onToggle: (h: string, add: boolean) => void }) {
  const kinds = useMemo(() => (frame ? frame.headers.map((_, i) => colKind(frame, i)) : []), [frame]);
  if (!frame) return <div className="flex h-[400px] items-center justify-center rounded-lg border border-dashed border-slate-300 text-sm text-slate-400">Loading the data…</div>;
  return (
    <div className="max-h-[440px] overflow-auto rounded-lg border border-slate-200">
      <table className="text-xs">
        <thead className="sticky top-0 z-10 bg-slate-50">
          <tr>
            <th className="border-b border-r border-slate-200 px-2 py-1.5 text-right font-normal text-slate-400">#</th>
            {frame.headers.map((h, i) => (
              <th key={i} onClick={e => onToggle(h, e.ctrlKey || e.metaKey || e.shiftKey)} className={cx('cursor-pointer select-none whitespace-nowrap border-b border-r border-slate-200 px-2.5 py-1.5 text-left align-top font-semibold', selected.includes(h) ? 'bg-blue-100 text-blue-800' : 'text-slate-700 hover:bg-slate-100')}>
                <span className={cx('mr-1.5 rounded px-1 py-px text-[9px] font-semibold', kinds[i] === 'date' ? 'bg-violet-100 text-violet-700' : kinds[i] === 'number' ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-200 text-slate-600')}>{KIND_BADGE[kinds[i]]}</span>{h}
                {profile?.[i] && <QualityBar p={profile[i]} />}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {frame.rows.slice(0, PREVIEW_SHOW).map((row, r) => (
            <tr key={r} className="border-b border-slate-100 hover:bg-slate-50/60">
              <td className="border-r border-slate-100 px-2 py-1 text-right text-slate-400">{r + 1}</td>
              {frame.headers.map((_, c) => { const v = row[c] ?? null; return <td key={c} className={cx('max-w-[260px] truncate whitespace-nowrap border-r border-slate-100 px-2.5 py-1', typeof v === 'number' && 'text-right tabular-nums', selected.includes(frame.headers[c]) && 'bg-blue-50/60', v === null && 'text-slate-300', typeof v === 'string' && /^#[A-Z/0!?]+[!?A]$/.test(v) && 'text-red-600')}>{v === null ? 'null' : cellText(v, frame.formats?.[c])}</td>; })}
            </tr>
          ))}
        </tbody>
      </table>
      {!frame.rows.length && <div className="p-6 text-center text-sm text-slate-500">No rows at this step.</div>}
      {frame.rows.length > PREVIEW_SHOW && <div className="px-3 py-1.5 text-xs text-slate-500">Showing {PREVIEW_SHOW} of {frame.rows.length.toLocaleString()} preview rows.</div>}
    </div>
  );
}

// ── One form per transform (also used to edit a step) ─────────────────────

const AGGS: Agg[] = ['sum', 'avg', 'count', 'countDistinct', 'min', 'max', 'median', 'first'];

const TITLES: Partial<Record<FormKind, string>> = {
  keepColumns: 'Choose columns to keep', removeColumns: 'Remove columns', renameColumn: 'Rename column', changeType: 'Change type', filterRows: 'Filter rows', sort: 'Sort',
  keepTop: 'Keep top rows', removeTop: 'Remove top rows', fillDown: 'Fill down', fillUp: 'Fill up', replaceValues: 'Replace values', textOp: 'Trim, clean or change case',
  splitColumn: 'Split column', mergeColumns: 'Merge columns', unpivot: 'Unpivot columns', unpivotOthers: 'Unpivot other columns', pivot: 'Pivot column', groupBy: 'Group by',
  merge: 'Merge with a table', append: 'Append tables', addConditional: 'Add conditional column', addCustom: 'Add custom column', fromExamples: 'Add column from examples', addIndex: 'Index column',
  removeDuplicates: 'Remove duplicates', keepDuplicates: 'Keep only duplicates', removeErrors: 'Remove rows with errors', changeTypes: 'Data types', cleanText: 'Trim and clean text',
  replaceBlanks: 'Replace blanks', extractText: 'Extract text', numberOp: 'Round or calculate numbers', datePart: 'Add date part', duplicateColumn: 'Duplicate column',
  reorderColumns: 'Move columns to the front', keepBottom: 'Keep bottom rows', removeBottom: 'Remove bottom rows', keepRange: 'Keep a range of rows',
};

/** Every setting a form can hold; each step kind reads the ones it needs. */
interface Fields {
  col: string; col2: string; many: string[]; text1: string; text2: string; text3: string; text4: string; num: string; num2: string;
  op: FilterOp; type: ColType; tOp: TextOp; dir: 'asc' | 'desc'; at: 'each' | 'first' | 'last'; by: 'delimiter' | 'length'; into: 'columns' | 'rows'; whole: boolean;
  agg: Agg; aggs: { column: string; agg: Agg; as?: string }[]; table: string; join: JoinKind; others: string[]; rkey: string;
  mode: ExtractMode; nOp: NumberOp; part: DatePart; newCol: boolean; types: { column: string; to: ColType }[];
}

function startFields(kind: FormKind, s: QueryStep | undefined, headers: string[], selected: string[], tables: string[]): Fields {
  const first = selected[0] ?? headers[0] ?? '';
  const f: Fields = {
    col: first, col2: headers.find(h => h !== first) ?? first, many: selected.length ? selected : [], text1: '', text2: '', text3: '', text4: '', num: '100', num2: '1',
    op: 'eq', type: 'number', tOp: 'trim', dir: 'asc', at: 'each', by: 'delimiter', into: 'columns', whole: false, agg: 'sum', aggs: [], table: tables[0] ?? '', join: 'left', others: [], rkey: '',
    mode: 'before', nOp: 'round', part: 'year', newCol: true, types: selected.map(c => ({ column: c, to: 'number' as ColType })),
  };
  if (kind === 'extractText' || kind === 'numberOp') f.num = kind === 'numberOp' ? '0' : '3';
  if (kind === 'keepRange') f.num = '10';
  if (kind === 'addIndex') { f.text1 = 'Index'; f.num = '1'; }
  if (!s) return f;
  switch (s.kind) {
    case 'keepColumns': case 'removeColumns': case 'fillDown': case 'fillUp': case 'unpivot': case 'cleanText': case 'reorderColumns': f.many = s.columns; break;
    case 'unpivotOthers': f.many = s.keep; break;
    case 'removeDuplicates': case 'keepDuplicates': case 'removeErrors': f.many = s.columns ?? []; break;
    case 'renameColumn': f.col = s.from; f.text1 = s.to; break;
    case 'changeType': f.col = s.column; f.type = s.to; break;
    case 'changeTypes': f.types = s.columns; break;
    case 'filterRows': f.col = s.column; f.op = s.op; f.text1 = s.value ?? ''; break;
    case 'sort': f.col = s.column; f.dir = s.dir; break;
    case 'keepTop': case 'removeTop': case 'keepBottom': case 'removeBottom': f.num = String(s.n); break;
    case 'keepRange': f.num = String(s.n); f.num2 = String(s.start); break;
    case 'replaceValues': f.col = s.column; f.text1 = s.find; f.text2 = s.replace; f.whole = !!s.wholeCell; break;
    case 'replaceBlanks': f.many = s.columns; f.text1 = s.value; break;
    case 'textOp': f.col = s.column; f.tOp = s.op; break;
    case 'splitColumn': f.col = s.column; f.by = s.by; f.text1 = s.delimiter ?? ''; f.at = s.at ?? 'each'; f.num = String(s.length ?? 3); f.into = s.into ?? 'columns'; break;
    case 'mergeColumns': f.many = s.columns; f.text1 = s.separator; f.text2 = s.name; break;
    case 'pivot': f.col = s.column; f.col2 = s.values; f.agg = s.agg; break;
    case 'groupBy': f.many = s.keys; f.aggs = s.aggs; break;
    case 'merge': f.col = s.leftKey; f.table = s.table; f.rkey = s.rightKey; f.join = s.join; f.others = s.columns; break;
    case 'append': f.others = s.tables; break;
    case 'addIndex': f.text1 = s.name; f.num = String(s.start); break;
    case 'addConditional': f.text1 = s.name; f.col = s.column; f.op = s.op; f.text2 = s.value ?? ''; f.text3 = s.then; f.text4 = s.else; break;
    case 'addCustom': f.text1 = s.name; f.text2 = s.expression; break;
    case 'fromExamples': f.text1 = s.name; f.many = s.columns; break;
    case 'extractText': f.col = s.column; f.mode = s.mode; f.num = String(s.n ?? 3); f.num2 = String(s.start ?? 1); f.text1 = s.delimiter ?? ''; f.text2 = s.end ?? ''; f.newCol = !!s.name; f.text3 = s.name ?? ''; break;
    case 'numberOp': f.col = s.column; f.nOp = s.op; f.num = String(s.value ?? 0); break;
    case 'datePart': f.col = s.column; f.part = s.part; f.text1 = s.name ?? ''; break;
    case 'duplicateColumn': f.col = s.column; f.text1 = s.name ?? ''; break;
  }
  return f;
}

function StepForm({ kind, initial, headers, selected, tables, onAdd, onCancel, onDraft, sample }: { kind: FormKind; initial?: QueryStep; headers: string[]; selected: string[]; tables: string[]; onAdd: (s: QueryStep) => void; onCancel: () => void; onDraft: (s: QueryStep | null) => void; sample?: Raw[][] }) {
  const [v, setV] = useState<Fields>(() => startFields(kind, initial, headers, selected, tables));
  // Column from examples: the rows as they were when the form opened, and what was typed for each
  const [rowsIn] = useState(() => sample ?? []);
  const [typed, setTyped] = useState<string[]>(() => (initial?.kind === 'fromExamples' ? initial.examples.map(e => e.output) : []));
  const set = <K extends keyof Fields>(k: K) => (x: Fields[K]) => setV(o => ({ ...o, [k]: x }));
  const rightHeaders = useMemo(() => (kind === 'merge' && v.table ? runContext().table(v.table)?.headers ?? [] : []), [kind, v.table]);
  useEffect(() => {
    if (kind === 'merge' && !rightHeaders.includes(v.rkey)) setV(o => ({ ...o, rkey: rightHeaders.find(h => h.toLowerCase() === o.col.toLowerCase()) ?? rightHeaders[0] ?? '' }));
  }, [rightHeaders, kind]);   // eslint-disable-line react-hooks/exhaustive-deps

  const opt = (hs: string[]) => hs.map(h => ({ value: h, label: h }));
  // an edited step may name a column the data no longer has; keep it in the list so it can be seen and changed
  const withCurrent = (hs: string[], c: string) => (c && !hs.includes(c) ? [c, ...hs] : hs);
  const colSel = (label: string, k: 'col' | 'col2' | 'rkey', hs = headers) => <Field label={label}><Select value={v[k]} onChange={set(k)} options={opt(withCurrent(hs, v[k]))} /></Field>;
  const chips = (all: string[], k: 'many' | 'others') => {
    const sel = v[k];
    return <div className="flex max-h-28 flex-wrap gap-1 overflow-auto">{[...all, ...sel.filter(x => !all.includes(x))].map(h => <button type="button" key={h} onClick={() => set(k)(sel.includes(h) ? sel.filter(x => x !== h) : [...sel, h])} className={cx('rounded-full border px-2.5 py-0.5 text-xs', sel.includes(h) ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50')}>{h}</button>)}</div>;
  };
  const txt = (label: string, k: 'text1' | 'text2' | 'text3' | 'text4', placeholder?: string, autoFocus?: boolean) => <Field label={label}><TextInput autoFocus={autoFocus} value={v[k]} placeholder={placeholder} onChange={e => set(k)(e.target.value)} /></Field>;
  const numIn = (label: string, k: 'num' | 'num2', min = 0) => <Field label={label}><TextInput type="number" min={min} value={v[k]} onChange={e => set(k)(e.target.value)} /></Field>;
  const n = (k: 'num' | 'num2') => (v[k] !== '' && isFinite(+v[k]) ? +v[k] : null);
  const needsValue = v.op !== 'blank' && v.op !== 'notBlank';
  const typeOpts = [{ value: 'number', label: 'Number' }, { value: 'date', label: 'Date' }, { value: 'text', label: 'Text' }, { value: 'boolean', label: 'True / False' }];

  let body: React.ReactNode = null;
  let step: QueryStep | null = null;
  switch (kind) {
    case 'keepColumns': case 'removeColumns': case 'fillDown': case 'fillUp': case 'unpivot': case 'unpivotOthers': case 'cleanText': case 'reorderColumns':
      body = <Field group label={kind === 'unpivotOthers' ? 'Keep these columns; all others become Attribute and Value rows' : kind === 'reorderColumns' ? 'Columns to move to the front, in order' : 'Columns'}>{chips(headers, 'many')}</Field>;
      if (v.many.length) step = kind === 'unpivotOthers' ? { kind, keep: v.many } : { kind, columns: v.many } as QueryStep;
      break;
    case 'removeDuplicates': case 'keepDuplicates': case 'removeErrors':
      body = <Field group label="Look at these columns (none picked = every column)">{chips(headers, 'many')}</Field>;
      step = { kind, ...(v.many.length ? { columns: v.many } : {}) };
      break;
    case 'renameColumn':
      body = <>{colSel('Column', 'col')}{txt('New name', 'text1', undefined, true)}</>;
      if (v.text1.trim()) step = { kind, from: v.col, to: v.text1.trim() };
      break;
    case 'changeType':
      body = <>{colSel('Column', 'col')}<Field label="Type"><Select value={v.type} onChange={x => set('type')(x as ColType)} options={typeOpts} /></Field></>;
      step = { kind, column: v.col, to: v.type };
      break;
    case 'changeTypes':
      body = <div className="space-y-1 sm:col-span-2 lg:col-span-4">
        {v.types.map((t, i) => (
          <div key={i} className="flex items-center gap-1">
            <Select value={t.column} onChange={c => set('types')(v.types.map((y, j) => (j === i ? { ...y, column: c } : y)))} options={opt(withCurrent(headers, t.column))} className="!w-56" />
            <Select value={t.to} onChange={x => set('types')(v.types.map((y, j) => (j === i ? { ...y, to: x as ColType } : y)))} options={typeOpts} className="!w-40" />
            <button type="button" aria-label="Remove" className="text-slate-400 hover:text-red-600" onClick={() => set('types')(v.types.filter((_, j) => j !== i))}><X className="h-4 w-4" /></button>
          </div>
        ))}
        <Btn size="sm" variant="ghost" onClick={() => set('types')([...v.types, { column: headers.find(h => !v.types.some(t => t.column === h)) ?? headers[0], to: 'number' }])}>Add a column</Btn>
      </div>;
      if (v.types.length) step = { kind, columns: v.types };
      break;
    case 'filterRows':
      body = <>{colSel('Keep rows where', 'col')}<Field label="Condition"><Select value={v.op} onChange={x => set('op')(x as FilterOp)} options={FILTER_OPS} /></Field>{needsValue && txt('Value', 'text1', undefined, true)}</>;
      if (!needsValue || v.text1 !== '') step = { kind, column: v.col, op: v.op, ...(needsValue ? { value: v.text1 } : {}) };
      break;
    case 'sort':
      body = <>{colSel('Sort by', 'col')}<Field label="Order"><Select value={v.dir} onChange={x => set('dir')(x as 'asc' | 'desc')} options={[{ value: 'asc', label: 'Ascending (A to Z, smallest first)' }, { value: 'desc', label: 'Descending (Z to A, largest first)' }]} /></Field></>;
      step = { kind, column: v.col, dir: v.dir };
      break;
    case 'keepTop': case 'removeTop': case 'keepBottom': case 'removeBottom':
      body = numIn('Number of rows', 'num');
      if (n('num') !== null && n('num')! >= 0) step = { kind, n: Math.floor(n('num')!) };
      break;
    case 'keepRange':
      body = <>{numIn('Start at row', 'num2', 1)}{numIn('Number of rows', 'num')}</>;
      if (n('num') !== null && n('num2') !== null && n('num2')! >= 1) step = { kind, start: Math.floor(n('num2')!), n: Math.max(0, Math.floor(n('num')!)) };
      break;
    case 'replaceValues':
      body = <>{colSel('In column', 'col')}{txt('Find', 'text1', undefined, true)}{txt('Replace with', 'text2')}<div className="self-end pb-1.5"><Checkbox checked={v.whole} onChange={set('whole')} label="Match the whole cell" /></div></>;
      if (v.text1 !== '') step = { kind, column: v.col, find: v.text1, replace: v.text2, wholeCell: v.whole };
      break;
    case 'replaceBlanks':
      body = <><Field group label="In columns">{chips(headers, 'many')}</Field>{txt('Put this in empty cells', 'text1', '0 or Unknown')}</>;
      if (v.many.length) step = { kind, columns: v.many, value: v.text1 };
      break;
    case 'textOp':
      body = <>{colSel('Column', 'col')}<Field label="Change"><Select value={v.tOp} onChange={x => set('tOp')(x as TextOp)} options={[{ value: 'trim', label: 'Trim extra spaces' }, { value: 'clean', label: 'Clean hidden characters' }, { value: 'upper', label: 'UPPERCASE' }, { value: 'lower', label: 'lowercase' }, { value: 'proper', label: 'Capitalize Each Word' }]} /></Field></>;
      step = { kind, column: v.col, op: v.tOp };
      break;
    case 'splitColumn':
      body = <>{colSel('Column', 'col')}<Field label="Split by"><Select value={v.by} onChange={x => set('by')(x as 'delimiter' | 'length')} options={[{ value: 'delimiter', label: 'A delimiter' }, { value: 'length', label: 'Number of characters' }]} /></Field>
        {v.by === 'delimiter' ? <>{txt('Delimiter', 'text1', ',', true)}{v.into === 'columns' && <Field label="Split at"><Select value={v.at} onChange={x => set('at')(x as 'each' | 'first' | 'last')} options={[{ value: 'each', label: 'Each occurrence' }, { value: 'first', label: 'The first one only' }, { value: 'last', label: 'The last one only' }]} /></Field>}</>
          : numIn('Characters per part', 'num', 1)}
        <Field label="Into"><Select value={v.into} onChange={x => set('into')(x as 'columns' | 'rows')} options={[{ value: 'columns', label: 'New columns' }, { value: 'rows', label: 'New rows (one per part)' }]} /></Field></>;
      step = v.by === 'delimiter'
        ? { kind, column: v.col, by: 'delimiter', delimiter: v.text1 === '' ? ',' : v.text1.replace(/\\t/g, '\t'), at: v.into === 'rows' ? 'each' : v.at, ...(v.into === 'rows' ? { into: 'rows' as const } : {}) }
        : { kind, column: v.col, by: 'length', length: Math.max(1, Math.floor(n('num') || 1)), ...(v.into === 'rows' ? { into: 'rows' as const } : {}) };
      break;
    case 'mergeColumns':
      body = <><Field group label="Columns, in order">{chips(headers, 'many')}</Field>{txt('Separator', 'text1', 'space')}{txt('New column name', 'text2', 'Merged')}</>;
      if (v.many.length > 1) step = { kind, columns: v.many, separator: v.text1 === '' ? ' ' : v.text1, name: v.text2.trim() || 'Merged' };
      break;
    case 'extractText': {
      const m = v.mode;
      body = <>{colSel('From column', 'col')}
        <Field label="Extract"><Select value={m} onChange={x => set('mode')(x as ExtractMode)} options={(Object.keys(EXTRACT_LABEL) as ExtractMode[]).map(k => ({ value: k, label: EXTRACT_LABEL[k] }))} /></Field>
        {m === 'range' && numIn('Start at character', 'num2', 1)}
        {(m === 'first' || m === 'last' || m === 'range') && numIn('Number of characters', 'num', 1)}
        {(m === 'before' || m === 'after' || m === 'between') && txt(m === 'between' ? 'Start delimiter' : 'Delimiter', 'text1', '-', true)}
        {m === 'between' && txt('End delimiter', 'text2', '-')}
        <div className="self-end pb-1.5"><Checkbox checked={v.newCol} onChange={set('newCol')} label="Into a new column" /></div>
        {v.newCol && txt('New column name', 'text3', `${v.col} extract`)}</>;
      const ok = (m === 'before' || m === 'after' || m === 'between') ? v.text1 !== '' : true;
      if (ok) step = { kind, column: v.col, mode: m, ...(m === 'first' || m === 'last' || m === 'range' ? { n: Math.max(1, Math.floor(n('num') || 1)) } : {}), ...(m === 'range' ? { start: Math.max(1, Math.floor(n('num2') || 1)) } : {}),
        ...(m === 'before' || m === 'after' || m === 'between' ? { delimiter: v.text1 } : {}), ...(m === 'between' ? { end: v.text2 } : {}), ...(v.newCol ? { name: v.text3.trim() || `${v.col} extract` } : {}) };
      break;
    }
    case 'numberOp': {
      const round = v.nOp.startsWith('round');
      body = <>{colSel('Column', 'col')}<Field label="Change"><Select value={v.nOp} onChange={x => set('nOp')(x as NumberOp)} options={(Object.keys(NUMBER_OP_LABEL) as NumberOp[]).map(k => ({ value: k, label: NUMBER_OP_LABEL[k] }))} /></Field>
        {v.nOp !== 'abs' && numIn(round ? 'Decimal places' : 'Number', 'num', round ? 0 : -1e15)}</>;
      if (v.nOp === 'abs') step = { kind, column: v.col, op: v.nOp };
      else if (n('num') !== null && !(v.nOp === 'divide' && n('num') === 0)) step = { kind, column: v.col, op: v.nOp, value: round ? Math.floor(n('num')!) : n('num')! };
      break;
    }
    case 'datePart':
      body = <>{colSel('Date column', 'col')}<Field label="Part"><Select value={v.part} onChange={x => set('part')(x as DatePart)} options={(Object.keys(DATE_PART_LABEL) as DatePart[]).map(k => ({ value: k, label: k === 'dayOfWeek' ? 'Day of week (Monday = 1)' : DATE_PART_LABEL[k] }))} /></Field>{txt('New column name', 'text1', DATE_PART_LABEL[v.part])}</>;
      step = { kind, column: v.col, part: v.part, ...(v.text1.trim() ? { name: v.text1.trim() } : {}) };
      break;
    case 'duplicateColumn':
      body = <>{colSel('Column', 'col')}{txt('New column name', 'text1', `${v.col} - Copy`)}</>;
      step = { kind, column: v.col, ...(v.text1.trim() ? { name: v.text1.trim() } : {}) };
      break;
    case 'addIndex':
      body = <>{txt('Column name', 'text1', 'Index', true)}{numIn('Start at', 'num')}</>;
      step = { kind, name: v.text1.trim() || 'Index', start: Math.floor(n('num') ?? 1) };
      break;
    case 'pivot':
      body = <>{colSel('Make a column for each value of', 'col')}{colSel('Values from', 'col2')}<Field label="Combine values with"><Select value={v.agg} onChange={x => set('agg')(x as Agg)} options={[...AGGS.map(a => ({ value: a, label: AGG_LABEL[a] })), { value: 'none', label: "Don't combine (first value)" }]} /></Field></>;
      if (v.col !== v.col2) step = { kind, column: v.col, values: v.col2, agg: v.agg };
      break;
    case 'groupBy':
      body = <>
        <Field group label="Group by">{chips(headers, 'many')}</Field>
        <Field group label="Values">
          <div className="space-y-1">
            {v.aggs.map((a, i) => (
              <div key={i} className="flex gap-1">
                <Select value={a.agg} onChange={x => set('aggs')(v.aggs.map((y, j) => (j === i ? { ...y, agg: x as Agg } : y)))} options={AGGS.map(g => ({ value: g, label: AGG_LABEL[g] }))} className="!w-32" />
                <Select value={a.column} onChange={x => set('aggs')(v.aggs.map((y, j) => (j === i ? { ...y, column: x } : y)))} options={opt(withCurrent(headers, a.column))} />
                <button type="button" aria-label="Remove value" className="text-slate-400 hover:text-red-600" onClick={() => set('aggs')(v.aggs.filter((_, j) => j !== i))}><X className="h-4 w-4" /></button>
              </div>
            ))}
            <Btn size="sm" variant="ghost" onClick={() => set('aggs')([...v.aggs, { column: headers.find(h => !v.many.includes(h)) ?? headers[0], agg: 'sum' }])}>Add a value</Btn>
          </div>
        </Field>
      </>;
      if (v.many.length || v.aggs.length) step = { kind, keys: v.many, aggs: v.aggs };
      break;
    case 'merge':
      body = <>{colSel('Match on column', 'col')}<Field label="Table"><Select value={v.table} onChange={set('table')} options={opt(withCurrent(tables, v.table))} /></Field>{colSel('Matching column', 'rkey', rightHeaders)}
        <Field label="Join kind"><Select value={v.join} onChange={x => set('join')(x as JoinKind)} options={[{ value: 'left', label: 'Left outer (all rows here)' }, { value: 'inner', label: 'Inner (matches only)' }, { value: 'right', label: 'Right outer (all rows there)' }, { value: 'full', label: 'Full outer (all rows)' }, { value: 'anti', label: 'Left anti (rows with no match)' }]} /></Field>
        {v.join !== 'anti' && <Field group label="Columns to bring in">{chips(rightHeaders.filter(h => h !== v.rkey), 'others')}</Field>}</>;
      if (v.table && v.rkey && (v.join === 'anti' || v.others.length)) step = { kind, table: v.table, leftKey: v.col, rightKey: v.rkey, join: v.join, columns: v.join === 'anti' ? [] : v.others };
      break;
    case 'append':
      body = <Field group label="Add the rows of">{chips(tables, 'others')}</Field>;
      if (v.others.length) step = { kind, tables: v.others };
      break;
    case 'addConditional':
      body = <>{txt('New column name', 'text1', undefined, true)}{colSel('If', 'col')}<Field label="Condition"><Select value={v.op} onChange={x => set('op')(x as FilterOp)} options={FILTER_OPS} /></Field>{needsValue && txt('Value', 'text2')}
        {txt('Then', 'text3')}{txt('Otherwise', 'text4')}</>;
      if (v.text1.trim()) step = { kind, name: v.text1.trim(), column: v.col, op: v.op, value: v.text2, then: v.text3, else: v.text4 };
      break;
    case 'addCustom':
      body = <>{txt('New column name', 'text1', undefined, true)}
        <div className="sm:col-span-2"><Field label="Formula" hint={<>Use column names in square brackets, for example [Price] * [Quantity] or [First] &amp; &quot; &quot; &amp; [Last]. Columns: {headers.slice(0, 8).map(h => `[${h}]`).join(' ')}</>}><TextInput value={v.text2} onChange={e => set('text2')(e.target.value)} placeholder="[Price] * [Quantity]" /></Field></div></>;
      if (v.text1.trim() && v.text2.trim()) step = { kind, name: v.text1.trim(), expression: v.text2.trim() };
      break;
    case 'fromExamples': {
      const srcCols = v.many.length ? v.many : headers;
      const idx = srcCols.map(c => headers.indexOf(c)).filter(i => i >= 0);
      const srcOf = (r: Raw[]) => idx.map(i => (r[i] === null || r[i] === undefined ? '' : String(r[i])));
      const examples = rowsIn.map((r, i) => ({ sources: srcOf(r), output: typed[i] ?? '' })).filter(e => e.output.trim() !== '');
      const pieces = examples.length ? learn(examples) : null;
      body = <>
        {txt('New column name', 'text1', 'Custom', true)}
        <div className="sm:col-span-2 lg:col-span-3"><Field group label="Learn from these columns (none picked: all)">{chips(headers, 'many')}</Field></div>
        <div className="sm:col-span-2 lg:col-span-4">
          <div className="mb-1 text-xs text-slate-600">Type what the new column should say for a row or two. The rest fills in from the pattern, as Power Query's Column from Examples.</div>
          <div className="max-h-64 overflow-auto rounded border border-slate-200 bg-white">
            <table className="w-full text-xs"><tbody>
              {rowsIn.map((r, i) => {
                const guess = pieces && !(typed[i] ?? '').trim() ? runProgram(pieces, srcOf(r)) : null;
                return <tr key={i} className="border-t border-slate-100 first:border-t-0">
                  <td className="max-w-[260px] truncate px-2 py-1 text-slate-600" title={srcOf(r).join(' · ')}>{srcOf(r).join(' · ')}</td>
                  <td className="w-1/2 px-1 py-0.5"><input aria-label={`Example for row ${i + 1}`} value={typed[i] ?? ''} placeholder={guess ?? (i === 0 ? 'Type an example' : '')} onChange={e => setTyped(t => { const n = [...t]; n[i] = e.target.value; return n; })}
                    className={cx('w-full rounded border px-1.5 py-0.5 focus:border-blue-500 focus:outline-none', (typed[i] ?? '').trim() ? 'border-blue-300 bg-blue-50/50' : 'border-slate-200 placeholder:text-emerald-700/70')} /></td>
                </tr>;
              })}
            </tbody></table>
          </div>
          <div className={cx('mt-1 text-xs', !examples.length ? 'text-slate-500' : pieces ? 'text-emerald-700' : 'text-amber-700')}>
            {!examples.length ? 'No examples yet.' : pieces ? `Pattern found from ${examples.length} example${examples.length === 1 ? '' : 's'}: the green text shows what the other rows get.` : 'No single pattern gives all of these. Check the examples, or pick fewer source columns.'}
          </div>
        </div>
      </>;
      if (pieces) step = { kind, name: v.text1.trim() || 'Custom', columns: idx.map(i => headers[i]), pieces, examples };
      break;
    }
    default: return null;
  }
  const key = step ? JSON.stringify(step) : '';
  useEffect(() => { onDraft(key ? (JSON.parse(key) as QueryStep) : null); }, [key]);   // eslint-disable-line react-hooks/exhaustive-deps
  return (
    <form className="mb-3 rounded-lg border border-blue-200 bg-blue-50/50 p-3" onSubmit={e => { e.preventDefault(); if (step) onAdd(step); }}>
      <div className="mb-2 flex items-baseline gap-2 text-sm font-semibold text-slate-800">{initial ? `Edit step: ${TITLES[kind]}` : TITLES[kind]}<span className="text-xs font-normal text-slate-500">The preview below shows the result before you {initial ? 'save the change' : 'add the step'}.</span></div>
      <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-4">{body}</div>
      <div className="mt-3 flex justify-end gap-2"><Btn size="sm" onClick={onCancel}>Cancel</Btn><Btn size="sm" variant="primary" type="submit" disabled={!step}>{initial ? 'Save change' : 'Add step'}</Btn></div>
    </form>
  );
}
