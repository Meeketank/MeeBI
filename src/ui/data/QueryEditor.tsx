// The query editor (like Power Query): a live preview of the data, a toolbar
// of transforms, and the Applied Steps list. Click a step to see the data as
// it was at that point; new steps go in after the selected one.

import { useEffect, useMemo, useRef, useState } from 'react';
import { incrementalBlocker } from '../../engine/incremental';
import { ListOrdered, X, ArrowUp, ArrowDown, Columns, Rows, Wand2, Combine, Database, Play, Save, AlertTriangle, Zap, Code2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, Select, TextInput, Field, Checkbox, Menu, MenuTrigger, cx, type MenuItem } from '../common';
import type { SavedQuery } from '../../engine/queries';
import { describeSource, SOURCE_LABEL } from '../../engine/queries';
import { describeQueryStep, FILTER_OPS, type Frame, type QueryStep, type FilterOp, type ColType, type TextOp, type JoinKind } from '../../engine/pipeline';
import type { Agg, Raw } from '../../engine/types';
import { AGG_LABEL } from '../../engine/model';
import { formatValue } from '../../engine/format';
import { readSource, readMSource, runSavedQuery, sourceColumns, type RunOutput } from '../../io/sources';
import { describeM, type MStepInfo } from '../../engine/mSteps';
import { AdvancedEditor } from './AdvancedEditor';
import { runContext, loadQuery, safeName } from './queryRuntime';

type FormKind = QueryStep['kind'];

const PREVIEW_SHOW = 200;

export function QueryEditor({ onClose, initial, startAdvanced }: { onClose: () => void; initial: SavedQuery; startAdvanced?: boolean }) {
  const [q, setQ] = useState<SavedQuery>(initial);
  const [sel, setSel] = useState(initial.steps.length);   // number of steps applied in the preview
  const [src, setSrc] = useState<Frame | null>(null);
  const [srcErr, setSrcErr] = useState('');
  const [out, setOut] = useState<RunOutput | null>(null);
  const [running, setRunning] = useState(false);
  const [cols, setCols] = useState<string[]>([]);
  const [form, setForm] = useState<FormKind | null>(null);
  const [loading, setLoading] = useState(false);
  const [advanced, setAdvanced] = useState(!!startAdvanced);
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

  // read the source once (API calls, folders and tables); SQL sources run per preview instead
  useEffect(() => {
    if (sqlSource) return;
    let live = true;
    setSrcErr('');
    setSrc(null);
    setOut(null);
    readSource(q.source, runContext()).then(f => { if (live) setSrc(f); }).catch(e => { if (live) setSrcErr((e as Error).message); });
    return () => { live = false; };
  }, [q.source, sqlSource]);

  const seq = useRef(0);
  useEffect(() => {
    if (!sqlSource && !src) return;
    const my = ++seq.current;
    setRunning(true);
    const t = window.setTimeout(() => {
      runSavedQuery(q, runContext(), { preview: true, upTo: sel, cached: src ?? undefined })
        .then(r => { if (my === seq.current) setOut(r); })
        .catch(e => { if (my === seq.current) setOut({ frame: { headers: [], rows: [] }, folded: 0, error: { step: -1, message: (e as Error).message } }); })
        .finally(() => { if (my === seq.current) setRunning(false); });
    }, 120);
    return () => window.clearTimeout(t);
  }, [q, sel, src, sqlSource]);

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

  const applyM = (next: SavedQuery, note: string) => {
    setQ(next);
    setSel(next.steps.length);
    setMAt(null);
    setAdvanced(false);
    useStore.getState().toast(note, 'info');
  };
  const addStep = (s: QueryStep) => {
    setMAt(null);
    setQ(x => ({ ...x, steps: [...x.steps.slice(0, sel), s, ...x.steps.slice(sel)] }));
    setSel(n => n + 1);
    setForm(null);
  };
  const removeStep = (i: number) => { setQ(x => ({ ...x, steps: x.steps.filter((_, k) => k !== i) })); setSel(n => (n > i ? n - 1 : n)); };
  const moveStep = (i: number, d: -1 | 1) => setQ(x => { const s = [...x.steps]; const j = i + d; if (j < 0 || j >= s.length) return x; [s[i], s[j]] = [s[j], s[i]]; return { ...x, steps: s }; });

  const quick = (s: QueryStep) => addStep(s);
  const one = cols[0];
  const menus: { label: string; icon: React.ReactNode; items: MenuItem[] }[] = [
    { label: 'Columns', icon: <Columns className="h-4 w-4" />, items: [
      { label: 'Choose columns to keep', onClick: () => setForm('keepColumns') },
      { label: cols.length ? `Remove ${cols.length === 1 ? one : `${cols.length} columns`}` : 'Remove columns', onClick: () => (cols.length ? quick({ kind: 'removeColumns', columns: cols }) : setForm('removeColumns')) },
      { label: 'Rename column', onClick: () => setForm('renameColumn') },
      { label: 'Change type', onClick: () => setForm('changeType') },
      { divider: true },
      { label: 'Split column', onClick: () => setForm('splitColumn') },
      { label: 'Merge columns', onClick: () => setForm('mergeColumns') },
      { divider: true },
      { label: 'Add index column', onClick: () => quick({ kind: 'addIndex', name: 'Index', start: 1 }) },
      { label: 'Add conditional column', onClick: () => setForm('addConditional') },
      { label: 'Add custom column', onClick: () => setForm('addCustom') },
    ] },
    { label: 'Rows', icon: <Rows className="h-4 w-4" />, items: [
      { label: 'Filter rows', onClick: () => setForm('filterRows') },
      { label: 'Sort', onClick: () => setForm('sort') },
      { label: 'Keep top rows', onClick: () => setForm('keepTop') },
      { label: 'Remove top rows', onClick: () => setForm('removeTop') },
      { divider: true },
      { label: cols.length ? `Remove duplicates by ${cols.length === 1 ? one : `${cols.length} columns`}` : 'Remove duplicate rows', onClick: () => quick({ kind: 'removeDuplicates', ...(cols.length ? { columns: cols } : {}) }) },
      { label: 'Remove blank rows', onClick: () => quick({ kind: 'removeBlankRows' }) },
      { label: 'Use first row as headers', onClick: () => quick({ kind: 'promoteHeaders' }) },
    ] },
    { label: 'Transform', icon: <Wand2 className="h-4 w-4" />, items: [
      { label: 'Fill down', onClick: () => (cols.length ? quick({ kind: 'fillDown', columns: cols }) : setForm('fillDown')) },
      { label: 'Fill up', onClick: () => (cols.length ? quick({ kind: 'fillUp', columns: cols }) : setForm('fillUp')) },
      { label: 'Replace values', onClick: () => setForm('replaceValues') },
      { label: 'Trim, clean or change case', onClick: () => setForm('textOp') },
      { divider: true },
      { label: cols.length ? `Unpivot ${cols.length === 1 ? one : `${cols.length} columns`}` : 'Unpivot columns', onClick: () => (cols.length ? quick({ kind: 'unpivot', columns: cols }) : setForm('unpivot')) },
      { label: cols.length ? 'Unpivot other columns' : 'Unpivot other columns', onClick: () => (cols.length ? quick({ kind: 'unpivotOthers', keep: cols }) : setForm('unpivotOthers')) },
      { label: 'Pivot column', onClick: () => setForm('pivot') },
      { label: 'Group by', onClick: () => setForm('groupBy') },
    ] },
    { label: 'Combine', icon: <Combine className="h-4 w-4" />, items: [
      { label: 'Merge with a table (join)', onClick: () => setForm('merge') },
      { label: 'Append tables', onClick: () => setForm('append') },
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

  const stepErr = out?.error;
  const shownErr = shown?.error;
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
        <Btn onClick={() => { save(); useStore.getState().toast(`Saved query ${safeName(q.name)}.`, 'success'); onClose(); }}><Save className="h-3.5 w-3.5" />Save</Btn>
        <Btn variant="primary" disabled={loading || !!stepErr} onClick={load}><Play className="h-3.5 w-3.5" />{loading ? 'Loading…' : q.tableId ? 'Save and refresh table' : 'Load to a new sheet'}</Btn>
      </>}>
      <div className="mb-3 flex flex-wrap items-center gap-2">
        <TextInput aria-label="Query name" value={q.name} onChange={e => setQ(x => ({ ...x, name: e.target.value }))} className="!w-56 font-medium" />
        <span className="truncate text-xs text-slate-500" title={describeSource(q.source)}>{SOURCE_LABEL[q.source.kind]}: {describeSource(q.source)}</span>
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
      {advanced && <AdvancedEditor query={q} tables={tableNames} onCancel={() => setAdvanced(false)} onDone={applyM} />}
      {!advanced && form && <StepForm kind={form} headers={headers} selected={cols} tables={tables.map(t => t.name)} onAdd={addStep} onCancel={() => setForm(null)} />}
      {!advanced && <div className="grid min-h-[420px] gap-3 lg:grid-cols-[1fr_300px]">
        <div className="min-w-0">
          {mAt === null && srcErr ? <Problem text={srcErr} /> : shownErr ? <Problem text={shownErr.step >= 0 ? `Step ${shownErr.step + 1 + (mInfo?.length ?? 0)} (${describeQueryStep(q.steps[shownErr.step])}) can't run: ${shownErr.message}` : shownErr.message} /> : null}
          <Preview frame={frame} selected={cols} onToggle={(h, add) => setCols(c => (add ? (c.includes(h) ? c.filter(x => x !== h) : [...c, h]) : c.length === 1 && c[0] === h ? [] : [h]))} />
          <p className="mt-1.5 text-[11px] text-slate-500">Click a column heading to select it (Ctrl or Shift for more), then pick a transform. Steps go in after the highlighted step.</p>
        </div>
        <div className="rounded-lg border border-slate-200 bg-slate-50/60 p-2">
          <div className="mb-1 flex items-center gap-1.5 px-1 text-xs font-semibold uppercase tracking-wide text-slate-500"><ListOrdered className="h-3.5 w-3.5" />Applied steps</div>
          <ol className="space-y-0.5 text-sm">
            {mInfo
              ? mInfo.map((b, i) => {
                const last = i === mInfo.length - 1;
                return <StepRow key={`m${i}`} n={i + 1} badge="M" label={b.english} title={`${b.name} = ${b.code}`} active={last ? mAt === null && sel === 0 : mAt === b.name} failed={last && !!srcErr}
                  onClick={() => { setSel(0); setMAt(last ? null : b.name); }} />;
              })
              : <StepRow n={0} label={`Source: ${SOURCE_LABEL[q.source.kind]}`} active={sel === 0} onClick={() => setSel(0)} />}
            {q.steps.map((s, i) => (
              <StepRow key={i} n={i + 1 + (mInfo?.length ?? 0)} label={describeQueryStep(s)} active={mAt === null && sel === i + 1} failed={stepErr?.step === i} pushed={!!out && i < out.folded}
                onClick={() => { setMAt(null); setSel(i + 1); }} onRemove={() => removeStep(i)} onUp={i > 0 ? () => moveStep(i, -1) : undefined} onDown={i < q.steps.length - 1 ? () => moveStep(i, 1) : undefined} />
            ))}
          </ol>
          {mInfo && <p className="px-1 pt-2 text-[11px] text-slate-500">Steps marked M run as Power Query M. Open the Advanced Editor to change them.</p>}
          {!q.steps.length && !mInfo && <p className="px-1 pt-2 text-xs text-slate-500">No steps yet. Every change you make is recorded here and repeated on each refresh.</p>}
        </div>
      </div>}
    </Modal>
  );
}

function Problem({ text }: { text: string }) {
  return <div className="mb-2 flex items-start gap-2 rounded-lg bg-amber-50 p-2.5 text-sm text-amber-800"><AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" />{text}</div>;
}

function StepRow({ n, label, title, badge, active, failed, pushed, onClick, onRemove, onUp, onDown }: { n: number; label: string; title?: string; badge?: string; active: boolean; failed?: boolean; pushed?: boolean; onClick: () => void; onRemove?: () => void; onUp?: () => void; onDown?: () => void }) {
  return (
    <li className={cx('group flex items-start gap-1.5 rounded-md px-1.5 py-1', active ? 'bg-blue-600 text-white' : 'hover:bg-white')}>
      <button type="button" onClick={onClick} className="flex min-w-0 flex-1 items-start gap-1.5 text-left leading-5">
        <span className={cx('flex h-5 w-5 shrink-0 items-center justify-center rounded-full text-[10px] font-semibold', active ? 'bg-white/20' : failed ? 'bg-amber-100 text-amber-700' : 'bg-slate-200 text-slate-600')}>{n}</span>
        <span className="line-clamp-2 break-words" title={title ?? label}>{label}</span>
        {badge && <span className={cx('shrink-0 rounded px-1 text-[9px] font-semibold leading-4', active ? 'bg-white/20' : 'bg-violet-100 text-violet-700')}>{badge}</span>}
        {pushed && <span title="Runs inside the source"><Zap className={cx('h-3 w-3 shrink-0', active ? 'text-white' : 'text-emerald-600')} /></span>}
      </button>
      {onRemove && (
        <span className={cx('flex shrink-0 items-center opacity-0 group-hover:opacity-100', active && 'opacity-100')}>
          {onUp && <button type="button" title="Move up" onClick={onUp} className="rounded p-0.5 hover:bg-black/10"><ArrowUp className="h-3 w-3" /></button>}
          {onDown && <button type="button" title="Move down" onClick={onDown} className="rounded p-0.5 hover:bg-black/10"><ArrowDown className="h-3 w-3" /></button>}
          <button type="button" title="Remove this step" onClick={onRemove} className="rounded p-0.5 hover:bg-black/10"><X className="h-3.5 w-3.5" /></button>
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

function Preview({ frame, selected, onToggle }: { frame: Frame | null; selected: string[]; onToggle: (h: string, add: boolean) => void }) {
  const kinds = useMemo(() => (frame ? frame.headers.map((_, i) => colKind(frame, i)) : []), [frame]);
  if (!frame) return <div className="flex h-[400px] items-center justify-center rounded-lg border border-dashed border-slate-300 text-sm text-slate-400">Loading the data…</div>;
  return (
    <div className="max-h-[440px] overflow-auto rounded-lg border border-slate-200">
      <table className="text-xs">
        <thead className="sticky top-0 z-10 bg-slate-50">
          <tr>
            <th className="border-b border-r border-slate-200 px-2 py-1.5 text-right font-normal text-slate-400">#</th>
            {frame.headers.map((h, i) => (
              <th key={i} onClick={e => onToggle(h, e.ctrlKey || e.metaKey || e.shiftKey)} className={cx('cursor-pointer select-none whitespace-nowrap border-b border-r border-slate-200 px-2.5 py-1.5 text-left font-semibold', selected.includes(h) ? 'bg-blue-100 text-blue-800' : 'text-slate-700 hover:bg-slate-100')}>
                <span className={cx('mr-1.5 rounded px-1 py-px text-[9px] font-semibold', kinds[i] === 'date' ? 'bg-violet-100 text-violet-700' : kinds[i] === 'number' ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-200 text-slate-600')}>{KIND_BADGE[kinds[i]]}</span>{h}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {frame.rows.slice(0, PREVIEW_SHOW).map((row, r) => (
            <tr key={r} className="border-b border-slate-100 hover:bg-slate-50/60">
              <td className="border-r border-slate-100 px-2 py-1 text-right text-slate-400">{r + 1}</td>
              {frame.headers.map((_, c) => { const v = row[c] ?? null; return <td key={c} className={cx('max-w-[260px] truncate whitespace-nowrap border-r border-slate-100 px-2.5 py-1', typeof v === 'number' && 'text-right tabular-nums', selected.includes(frame.headers[c]) && 'bg-blue-50/60', v === null && 'text-slate-300')}>{v === null ? 'null' : cellText(v, frame.formats?.[c])}</td>; })}
            </tr>
          ))}
        </tbody>
      </table>
      {!frame.rows.length && <div className="p-6 text-center text-sm text-slate-500">No rows at this step.</div>}
      {frame.rows.length > PREVIEW_SHOW && <div className="px-3 py-1.5 text-xs text-slate-500">Showing {PREVIEW_SHOW} of {frame.rows.length.toLocaleString()} preview rows.</div>}
    </div>
  );
}

// ── One form per transform ────────────────────────────────────────────────

const AGGS: Agg[] = ['sum', 'avg', 'count', 'countDistinct', 'min', 'max', 'median', 'first'];

const TITLES: Partial<Record<FormKind, string>> = {
  keepColumns: 'Choose columns to keep', removeColumns: 'Remove columns', renameColumn: 'Rename column', changeType: 'Change type', filterRows: 'Filter rows', sort: 'Sort',
  keepTop: 'Keep top rows', removeTop: 'Remove top rows', fillDown: 'Fill down', fillUp: 'Fill up', replaceValues: 'Replace values', textOp: 'Trim, clean or change case',
  splitColumn: 'Split column', mergeColumns: 'Merge columns', unpivot: 'Unpivot columns', unpivotOthers: 'Unpivot other columns', pivot: 'Pivot column', groupBy: 'Group by',
  merge: 'Merge with a table', append: 'Append tables', addConditional: 'Add conditional column', addCustom: 'Add custom column',
};

function StepForm({ kind, headers, selected, tables, onAdd, onCancel }: { kind: FormKind; headers: string[]; selected: string[]; tables: string[]; onAdd: (s: QueryStep) => void; onCancel: () => void }) {
  const first = selected[0] ?? headers[0] ?? '';
  const [col, setCol] = useState(first);
  const [col2, setCol2] = useState(headers.find(h => h !== first) ?? first);
  const [many, setMany] = useState<string[]>(selected.length ? selected : []);
  const [text1, setText1] = useState('');
  const [text2, setText2] = useState('');
  const [text3, setText3] = useState('');
  const [text4, setText4] = useState('');
  const [num, setNum] = useState('100');
  const [op, setOp] = useState<FilterOp>('eq');
  const [type, setType] = useState<ColType>('number');
  const [tOp, setTOp] = useState<TextOp>('trim');
  const [dir, setDir] = useState<'asc' | 'desc'>('asc');
  const [at, setAt] = useState<'each' | 'first' | 'last'>('each');
  const [by, setBy] = useState<'delimiter' | 'length'>('delimiter');
  const [whole, setWhole] = useState(false);
  const [agg, setAgg] = useState<Agg>('sum');
  const [aggs, setAggs] = useState<{ column: string; agg: Agg; as?: string }[]>([]);
  const [table, setTable] = useState(tables[0] ?? '');
  const [join, setJoin] = useState<JoinKind>('left');
  const [others, setOthers] = useState<string[]>([]);
  const rightHeaders = useMemo(() => (kind === 'merge' && table ? runContext().table(table)?.headers ?? [] : []), [kind, table]);
  const [rkey, setRkey] = useState('');
  useEffect(() => { if (kind === 'merge') setRkey(rightHeaders.find(h => h.toLowerCase() === col.toLowerCase()) ?? rightHeaders[0] ?? ''); }, [rightHeaders, kind]);   // eslint-disable-line react-hooks/exhaustive-deps

  const opt = (hs: string[]) => hs.map(h => ({ value: h, label: h }));
  const colSel = (label: string, v: string, set: (v: string) => void, hs = headers) => <Field label={label}><Select value={v} onChange={set} options={opt(hs)} /></Field>;
  const chips = (all: string[], sel: string[], set: (a: string[]) => void) => (
    <div className="flex max-h-28 flex-wrap gap-1 overflow-auto">{all.map(h => <button type="button" key={h} onClick={() => set(sel.includes(h) ? sel.filter(x => x !== h) : [...sel, h])} className={cx('rounded-full border px-2.5 py-0.5 text-xs', sel.includes(h) ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50')}>{h}</button>)}</div>
  );
  const needsValue = op !== 'blank' && op !== 'notBlank';

  let body: React.ReactNode = null;
  let step: QueryStep | null = null;
  switch (kind) {
    case 'keepColumns': case 'removeColumns': case 'fillDown': case 'fillUp': case 'unpivot': case 'unpivotOthers':
      body = <Field group label={kind === 'unpivotOthers' ? 'Keep these columns; all others become Attribute and Value rows' : 'Columns'}>{chips(headers, many, setMany)}</Field>;
      if (many.length) step = kind === 'unpivotOthers' ? { kind, keep: many } : { kind, columns: many } as QueryStep;
      break;
    case 'renameColumn':
      body = <>{colSel('Column', col, setCol)}<Field label="New name"><TextInput autoFocus value={text1} onChange={e => setText1(e.target.value)} /></Field></>;
      if (text1.trim()) step = { kind, from: col, to: text1.trim() };
      break;
    case 'changeType':
      body = <>{colSel('Column', col, setCol)}<Field label="Type"><Select value={type} onChange={v => setType(v as ColType)} options={[{ value: 'number', label: 'Number' }, { value: 'date', label: 'Date' }, { value: 'text', label: 'Text' }, { value: 'boolean', label: 'True / False' }]} /></Field></>;
      step = { kind, column: col, to: type };
      break;
    case 'filterRows':
      body = <>{colSel('Keep rows where', col, setCol)}<Field label="Condition"><Select value={op} onChange={v => setOp(v as FilterOp)} options={FILTER_OPS} /></Field>{needsValue && <Field label="Value"><TextInput autoFocus value={text1} onChange={e => setText1(e.target.value)} /></Field>}</>;
      if (!needsValue || text1 !== '') step = { kind, column: col, op, ...(needsValue ? { value: text1 } : {}) };
      break;
    case 'sort':
      body = <>{colSel('Sort by', col, setCol)}<Field label="Order"><Select value={dir} onChange={v => setDir(v as 'asc' | 'desc')} options={[{ value: 'asc', label: 'Ascending (A to Z, smallest first)' }, { value: 'desc', label: 'Descending (Z to A, largest first)' }]} /></Field></>;
      step = { kind, column: col, dir };
      break;
    case 'keepTop': case 'removeTop':
      body = <Field label="Number of rows"><TextInput autoFocus type="number" min={0} value={num} onChange={e => setNum(e.target.value)} /></Field>;
      if (+num >= 0 && num !== '') step = { kind, n: Math.floor(+num) };
      break;
    case 'replaceValues':
      body = <>{colSel('In column', col, setCol)}<Field label="Find"><TextInput autoFocus value={text1} onChange={e => setText1(e.target.value)} /></Field><Field label="Replace with"><TextInput value={text2} onChange={e => setText2(e.target.value)} /></Field><div className="self-end pb-1.5"><Checkbox checked={whole} onChange={setWhole} label="Match the whole cell" /></div></>;
      if (text1 !== '') step = { kind, column: col, find: text1, replace: text2, wholeCell: whole };
      break;
    case 'textOp':
      body = <>{colSel('Column', col, setCol)}<Field label="Change"><Select value={tOp} onChange={v => setTOp(v as TextOp)} options={[{ value: 'trim', label: 'Trim extra spaces' }, { value: 'clean', label: 'Clean hidden characters' }, { value: 'upper', label: 'UPPERCASE' }, { value: 'lower', label: 'lowercase' }, { value: 'proper', label: 'Capitalize Each Word' }]} /></Field></>;
      step = { kind, column: col, op: tOp };
      break;
    case 'splitColumn':
      body = <>{colSel('Column', col, setCol)}<Field label="Split by"><Select value={by} onChange={v => setBy(v as 'delimiter' | 'length')} options={[{ value: 'delimiter', label: 'A delimiter' }, { value: 'length', label: 'Number of characters' }]} /></Field>
        {by === 'delimiter' ? <><Field label="Delimiter"><TextInput autoFocus value={text1} placeholder="," onChange={e => setText1(e.target.value)} /></Field><Field label="Split at"><Select value={at} onChange={v => setAt(v as 'each' | 'first' | 'last')} options={[{ value: 'each', label: 'Each occurrence' }, { value: 'first', label: 'The first one only' }, { value: 'last', label: 'The last one only' }]} /></Field></>
          : <Field label="Characters per part"><TextInput type="number" min={1} value={num} onChange={e => setNum(e.target.value)} /></Field>}</>;
      step = by === 'delimiter' ? { kind, column: col, by, delimiter: text1 === '' ? ',' : text1.replace(/\\t/g, '\t'), at } : { kind, column: col, by, length: Math.max(1, Math.floor(+num || 1)) };
      break;
    case 'mergeColumns':
      body = <><Field group label="Columns, in order">{chips(headers, many, setMany)}</Field><Field label="Separator"><TextInput value={text1} placeholder="space" onChange={e => setText1(e.target.value)} /></Field><Field label="New column name"><TextInput value={text2} placeholder="Merged" onChange={e => setText2(e.target.value)} /></Field></>;
      if (many.length > 1) step = { kind, columns: many, separator: text1 === '' ? ' ' : text1, name: text2.trim() || 'Merged' };
      break;
    case 'pivot':
      body = <>{colSel('Make a column for each value of', col, setCol)}{colSel('Values from', col2, setCol2)}<Field label="Combine values with"><Select value={agg} onChange={v => setAgg(v as Agg)} options={[...AGGS.map(a => ({ value: a, label: AGG_LABEL[a] })), { value: 'none', label: "Don't combine (first value)" }]} /></Field></>;
      if (col !== col2) step = { kind, column: col, values: col2, agg };
      break;
    case 'groupBy':
      body = <>
        <Field group label="Group by">{chips(headers, many, setMany)}</Field>
        <Field group label="Values">
          <div className="space-y-1">
            {aggs.map((a, i) => (
              <div key={i} className="flex gap-1">
                <Select value={a.agg} onChange={v => setAggs(x => x.map((y, j) => (j === i ? { ...y, agg: v as Agg } : y)))} options={AGGS.map(g => ({ value: g, label: AGG_LABEL[g] }))} className="!w-32" />
                <Select value={a.column} onChange={v => setAggs(x => x.map((y, j) => (j === i ? { ...y, column: v } : y)))} options={opt(headers)} />
                <button type="button" className="text-slate-400 hover:text-red-600" onClick={() => setAggs(x => x.filter((_, j) => j !== i))}><X className="h-4 w-4" /></button>
              </div>
            ))}
            <Btn size="sm" variant="ghost" onClick={() => setAggs(x => [...x, { column: headers.find(h => !many.includes(h)) ?? headers[0], agg: 'sum' }])}>Add a value</Btn>
          </div>
        </Field>
      </>;
      if (many.length || aggs.length) step = { kind, keys: many, aggs };
      break;
    case 'merge':
      body = <>{colSel('Match on column', col, setCol)}<Field label="Table"><Select value={table} onChange={setTable} options={opt(tables)} /></Field>{colSel('Matching column', rkey, setRkey, rightHeaders)}
        <Field label="Join kind"><Select value={join} onChange={v => setJoin(v as JoinKind)} options={[{ value: 'left', label: 'Left outer (all rows here)' }, { value: 'inner', label: 'Inner (matches only)' }, { value: 'right', label: 'Right outer (all rows there)' }, { value: 'full', label: 'Full outer (all rows)' }, { value: 'anti', label: 'Left anti (rows with no match)' }]} /></Field>
        {join !== 'anti' && <Field group label="Columns to bring in">{chips(rightHeaders.filter(h => h !== rkey), others, setOthers)}</Field>}</>;
      if (table && rkey && (join === 'anti' || others.length)) step = { kind, table, leftKey: col, rightKey: rkey, join, columns: join === 'anti' ? [] : others };
      break;
    case 'append':
      body = <Field group label="Add the rows of">{chips(tables, others, setOthers)}</Field>;
      if (others.length) step = { kind, tables: others };
      break;
    case 'addConditional':
      body = <><Field label="New column name"><TextInput autoFocus value={text1} onChange={e => setText1(e.target.value)} /></Field>{colSel('If', col, setCol)}<Field label="Condition"><Select value={op} onChange={v => setOp(v as FilterOp)} options={FILTER_OPS} /></Field>{needsValue && <Field label="Value"><TextInput value={text2} onChange={e => setText2(e.target.value)} /></Field>}
        <Field label="Then"><TextInput value={text3} onChange={e => setText3(e.target.value)} /></Field><Field label="Otherwise"><TextInput value={text4} onChange={e => setText4(e.target.value)} /></Field></>;
      if (text1.trim()) step = { kind, name: text1.trim(), column: col, op, value: text2, then: text3, else: text4 };
      break;
    case 'addCustom':
      body = <><Field label="New column name"><TextInput autoFocus value={text1} onChange={e => setText1(e.target.value)} /></Field>
        <div className="sm:col-span-2"><Field label="Formula" hint={<>Use column names in square brackets, for example [Price] * [Quantity] or [First] &amp; &quot; &quot; &amp; [Last]. Columns: {headers.slice(0, 8).map(h => `[${h}]`).join(' ')}</>}><TextInput value={text2} onChange={e => setText2(e.target.value)} placeholder="[Price] * [Quantity]" /></Field></div></>;
      if (text1.trim() && text2.trim()) step = { kind, name: text1.trim(), expression: text2.trim() };
      break;
    default: return null;
  }
  return (
    <form className="mb-3 rounded-lg border border-blue-200 bg-blue-50/50 p-3" onSubmit={e => { e.preventDefault(); if (step) onAdd(step); }}>
      <div className="mb-2 text-sm font-semibold text-slate-800">{TITLES[kind]}</div>
      <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-4">{body}</div>
      <div className="mt-3 flex justify-end gap-2"><Btn size="sm" onClick={onCancel}>Cancel</Btn><Btn size="sm" variant="primary" type="submit" disabled={!step}>Add step</Btn></div>
    </form>
  );
}
