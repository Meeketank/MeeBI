// Grid tools: Find and Replace, Paste Special, threaded comments, note hover cards,
// data validation alerts, the Unhide sheets dialog and the Auto Fill options menu.

import { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { AlertOctagon, AlertTriangle, Info, Check, CheckCircle2, MessageSquare, MoreHorizontal, RotateCcw, Send, StickyNote, Trash2, X, UserPlus, UserCheck } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, TextInput, Select, Field, Checkbox, cx, ContextMenu, type MenuItem } from '../common';
import { colToLetters, cellKey } from '../../engine/address';
import { findAll, findPattern, commentAuthor, setCommentAuthor, type FindHit, type FindLookIn, type FindScope } from '../../engine/findReplace';
import { PASTE_OP_LABELS, PASTE_WHAT_LABELS, type PasteOp, type PasteWhat } from '../../engine/paste';
import { FILL_MODE_LABELS, fillModesFor, type FillMode } from '../../engine/fill';
import { isDateFormat } from '../../engine/format';
import { getRaw, getStyle } from '../../engine/workbook';
import type { CommentThread, Range } from '../../engine/types';
import { useEdit } from './edit';
import { commentPeople, mentionQuery, matchPeople, insertMention, findMentions, mentionSpans, needsMe } from '../../engine/comments';
import { askText } from '../ask';
import { bigBridge } from '../../store/bigBridge';
import { lastTsv } from './clipboard';

const cellName = (r: number, c: number) => `${colToLetters(c)}${r + 1}`;

// ── Find and Replace ─────────────────────────────────────────────────────

export function FindReplaceDialog({ replace: startReplace, onClose }: { replace: boolean; onClose: () => void }) {
  const [replace, setReplace] = useState(startReplace);
  const [find, setFind] = useState('');
  const [rep, setRep] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [whole, setWhole] = useState(false);
  const [regex, setRegex] = useState(false);
  const multi = useMemo(() => { const r = useStore.getState().selectedRange(); return r.r1 !== r.r2 || r.c1 !== r.c2; }, []);
  const [scope, setScope] = useState<FindScope>(multi ? 'selection' : 'sheet');
  const [lookIn, setLookIn] = useState<FindLookIn>('formulas');
  const [results, setResults] = useState<FindHit[] | null>(null);
  const [idx, setIdx] = useState(-1);
  const [error, setError] = useState<string | null>(null);
  // the selection is read once: jumping to a match moves it
  const selection = useRef<Range>(useStore.getState().selectedRange());
  const opts = () => ({ matchCase, whole, regex, scope, lookIn, sheetId: useStore.getState().activeSheetId, selection: selection.current });
  const reset = () => { setResults(null); setIdx(-1); setError(null); };

  useEffect(() => {
    if (!regex || !find) { setError(null); return; }
    const p = findPattern(find, { matchCase, whole, regex });
    setError(typeof p === 'string' ? p : null);
  }, [find, regex, matchCase, whole]);

  const search = (): FindHit[] => {
    const s = useStore.getState();
    const res = findAll(s.wb, find, opts(), (sid, r, c) => s.engine.getValue(sid, r, c), sid => s.engine.shownExtent(sid));
    if (typeof res === 'string') { setError(res); setResults([]); return []; }
    setResults(res);
    return res;
  };
  const goTo = (i: number, list = results ?? []) => {
    const hit = list[i];
    if (!hit) return;
    const s = useStore.getState();
    if (s.activeSheetId !== hit.sheetId) s.setActiveSheet(hit.sheetId);
    s.select(hit.sheetId, { r: hit.r, c: hit.c });
    window.dispatchEvent(new Event('meebi:reveal'));
    setIdx(i);
  };
  const notFound = () => useStore.getState().toast(`Couldn't find "${find}".`, 'info');
  const next = (dir = 1) => { const list = results ?? search(); if (!list.length) { notFound(); return; } goTo((idx + dir + list.length) % list.length, list); };
  const replaceOne = () => {
    const list = results ?? search();
    const hit = list[idx] ?? list[0];
    if (!hit) { notFound(); return; }
    if (idx < 0) { goTo(0, list); return; }   // first press shows the match, like Excel
    const s = useStore.getState();
    const n = s.findReplace(find, rep, { ...opts(), allSheets: false, scope: 'selection', sheetId: hit.sheetId, selection: { r1: hit.r, c1: hit.c, r2: hit.r, c2: hit.c } });
    if (!n) s.toast("That match can't be replaced (it's a formula result). Look in Formulas to change the formula.", 'info');
    const fresh = search();
    if (fresh.length) goTo(Math.min(idx, fresh.length - 1), fresh); else setIdx(-1);
  };
  const replaceAll = () => {
    const s = useStore.getState();
    const n = s.findReplace(find, rep, { ...opts(), allSheets: scope === 'workbook' });
    s.toast(n ? `Replaced ${n} occurrence${n > 1 ? 's' : ''}.` : `Couldn't find "${find}".`, n ? 'success' : 'info');
    reset();
  };
  const where = { cell: '', note: 'Note', comment: 'Comment' };
  return (
    <Modal title="Find and replace" onClose={onClose} width={600}
      footer={<>
        <Btn onClick={() => { const l = search(); if (!l.length && !error) notFound(); }} disabled={!find || !!error}>Find all</Btn>
        <Btn onClick={() => next(-1)} disabled={!find || !!error} title="Shift+Enter">Previous</Btn>
        <Btn onClick={() => next(1)} disabled={!find || !!error} variant={replace ? 'secondary' : 'primary'} title="Enter">Find next</Btn>
        {replace && <Btn onClick={replaceOne} disabled={!find || !!error}>Replace</Btn>}
        {replace && <Btn variant="primary" onClick={replaceAll} disabled={!find || !!error}>Replace all</Btn>}
      </>}>
      <div className="mb-3 flex gap-1 border-b border-slate-200">
        {([[false, 'Find'], [true, 'Replace']] as const).map(([v, l]) => (
          <button key={l} type="button" onClick={() => setReplace(v)} className={cx('-mb-px border-b-2 px-3 py-1.5 text-sm', replace === v ? 'border-blue-600 font-medium text-blue-700' : 'border-transparent text-slate-600 hover:text-slate-900')}>{l}</button>
        ))}
      </div>
      <div className="space-y-3">
        <Field label="Find what">
          <TextInput autoFocus value={find} className={regex ? 'font-mono' : undefined} placeholder={regex ? 'e.g. ^INV-\\d{4}$' : undefined}
            onChange={e => { setFind(e.target.value); reset(); }} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') next(e.shiftKey ? -1 : 1); }} />
        </Field>
        {replace && (
          <Field label="Replace with" hint={regex ? 'Use $1, $2 for the parts in brackets and $& for the whole match.' : undefined}>
            <TextInput value={rep} className={regex ? 'font-mono' : undefined} onChange={e => setRep(e.target.value)} onKeyDown={e => e.stopPropagation()} />
          </Field>
        )}
        {error && <p className="rounded bg-red-50 px-2 py-1 text-xs text-red-700">{error}</p>}
        <div className="grid grid-cols-2 gap-3">
          <Field label="Within">
            <Select value={scope} onChange={v => { setScope(v as FindScope); reset(); }} options={[{ value: 'selection', label: 'Selected cells' }, { value: 'sheet', label: 'This sheet' }, { value: 'workbook', label: 'Whole workbook' }]} />
          </Field>
          <Field label="Look in">
            <Select value={lookIn} onChange={v => { setLookIn(v as FindLookIn); reset(); }} options={[{ value: 'formulas', label: 'Formulas (as typed)' }, { value: 'values', label: 'Values (as shown)' }, { value: 'notes', label: 'Notes and comments' }]} />
          </Field>
        </div>
        <div className="flex flex-wrap gap-4">
          <Checkbox checked={matchCase} onChange={b => { setMatchCase(b); reset(); }} label="Match case" />
          <Checkbox checked={whole} onChange={b => { setWhole(b); reset(); }} label="Match entire cell" />
          <Checkbox checked={regex} onChange={b => { setRegex(b); reset(); }} label="Regular expressions" />
        </div>
        {results && (
          <div className="max-h-60 overflow-auto rounded border border-slate-200 text-sm">
            <div className="sticky top-0 flex bg-slate-50 px-2 py-1 text-xs text-slate-500">
              <span>{results.length >= 5000 ? 'First 5,000 matches' : `${results.length} match${results.length === 1 ? '' : 'es'}`}</span>
              {idx >= 0 && <span className="ml-auto">{idx + 1} of {results.length}</span>}
            </div>
            {results.slice(0, 1000).map((h, i) => (
              <button type="button" key={i} onClick={() => goTo(i)} className={cx('grid w-full grid-cols-[110px_64px_1fr] gap-2 px-2 py-1 text-left', i === idx ? 'bg-blue-50' : 'hover:bg-slate-50')}>
                <span className="truncate text-slate-500">{h.sheetName}</span>
                <span className="font-mono text-slate-600">{cellName(h.r, h.c)}</span>
                <span className="truncate">{where[h.where] && <span className="mr-1 rounded bg-amber-100 px-1 text-[10px] text-amber-800">{where[h.where]}</span>}{h.text}</span>
              </button>
            ))}
          </div>
        )}
      </div>
    </Modal>
  );
}

// ── Paste Special ────────────────────────────────────────────────────────

export function PasteSpecialDialog({ onClose }: { onClose: () => void }) {
  const clip = useStore(s => s.clipboard);
  const [what, setWhat] = useState<PasteWhat>('all');
  const [op, setOp] = useState<PasteOp>('none');
  const [skipBlanks, setSkipBlanks] = useState(false);
  const [transpose, setTranspose] = useState(false);
  const bb = bigBridge(useStore.getState().activeSheetId);
  const run = async (link = false) => {
    const s = useStore.getState();
    if (bb) {
      let t = '';
      try { t = await navigator.clipboard.readText(); } catch { /* use what was copied here */ }
      if (link) s.toast('Paste link points at cells of a sheet, so it is not available on a big table.', 'info');
      else void bb.pasteSpecial(t || lastTsv(), { what, op, skipBlanks, transpose });
      onClose();
      return;
    }
    if (!clip) return;
    const target = s.selectedRange();
    s.pasteSpecial({ r: target.r1, c: target.c1 }, clip, { what, op, skipBlanks, transpose, link });
    onClose();
  };
  const opsAllowed = !['formats', 'notes', 'validation', 'colWidths'].includes(what);
  return (
    <Modal title="Paste special" onClose={onClose} width={520}
      footer={<>
        <Btn variant="ghost" className="mr-auto" onClick={() => void run(true)} disabled={!clip && !bb} title="Paste formulas that point back at the copied cells">Paste link</Btn>
        <Btn onClick={onClose}>Cancel</Btn>
        <Btn variant="primary" onClick={() => void run()} disabled={!clip && !bb}>OK</Btn>
      </>}>
      {!clip && !bb ? <p className="text-sm text-slate-600">Copy some cells first (Ctrl+C), then open Paste special with Ctrl+Alt+V.</p> : (
        <div className="space-y-4" onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') void run(); }}>
          {clip && <p className="text-xs text-slate-500">Copied {clip.cut ? 'for moving' : ''} {clip.sheetName}!{cellName(clip.range.r1, clip.range.c1)}:{cellName(clip.range.r2, clip.range.c2)}</p>}
          <fieldset>
            <legend className="mb-1.5 text-xs font-semibold uppercase tracking-wide text-slate-500">Paste</legend>
            <div className="grid grid-cols-2 gap-x-4 gap-y-1">
              {PASTE_WHAT_LABELS.map(([v, l]) => (
                <label key={v} className="flex cursor-pointer items-center gap-2 text-sm text-slate-700">
                  <input type="radio" name="ps-what" checked={what === v} onChange={() => { setWhat(v); if (!['formats', 'notes', 'validation', 'colWidths'].includes(v)) return; setOp('none'); }} />{l}
                </label>
              ))}
            </div>
          </fieldset>
          <fieldset disabled={!opsAllowed} className={cx(!opsAllowed && 'opacity-50')}>
            <legend className="mb-1.5 text-xs font-semibold uppercase tracking-wide text-slate-500">Operation</legend>
            <div className="flex flex-wrap gap-x-4 gap-y-1">
              {PASTE_OP_LABELS.map(([v, l]) => (
                <label key={v} className="flex cursor-pointer items-center gap-2 text-sm text-slate-700">
                  <input type="radio" name="ps-op" checked={op === v} onChange={() => setOp(v)} />{l}
                </label>
              ))}
            </div>
          </fieldset>
          <div className="flex gap-6">
            <Checkbox checked={skipBlanks} onChange={setSkipBlanks} label="Skip blanks" />
            <Checkbox checked={transpose} onChange={setTranspose} label="Transpose" />
          </div>
        </div>
      )}
    </Modal>
  );
}

// ── Unhide sheets ────────────────────────────────────────────────────────

/** Excel's Insert / Delete dialog (Ctrl+Shift+Plus, Ctrl+Minus on cells): shift cells, or whole rows or columns. */
export function InsertCellsDialog({ onClose, insert }: { onClose: () => void; insert: boolean }) {
  const [pick, setPick] = useState<'move' | 'other' | 'row' | 'col'>('other');
  const opts: [typeof pick, string][] = insert
    ? [['move', 'Shift cells right'], ['other', 'Shift cells down'], ['row', 'Entire row'], ['col', 'Entire column']]
    : [['move', 'Shift cells left'], ['other', 'Shift cells up'], ['row', 'Entire row'], ['col', 'Entire column']];
  const run = () => {
    const s = useStore.getState();
    const rg = s.selectedRange();
    if (pick === 'row') { if (insert) s.insertRows(rg.r1, rg.r2 - rg.r1 + 1); else s.deleteRows(rg.r1, rg.r2 - rg.r1 + 1); }
    else if (pick === 'col') { if (insert) s.insertCols(rg.c1, rg.c2 - rg.c1 + 1); else s.deleteCols(rg.c1, rg.c2 - rg.c1 + 1); }
    else s.shiftCells(rg, pick === 'move' ? 'right' : 'down', insert);
    onClose();
  };
  return (
    <Modal title={insert ? 'Insert' : 'Delete'} onClose={onClose} width={320}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={run}>OK</Btn></>}>
      <div className="flex flex-col gap-2" onKeyDown={e => { if (e.key === 'Enter') { e.preventDefault(); run(); } }}>
        {opts.map(([k, label]) => (
          <label key={k} className="flex cursor-pointer items-center gap-2 text-sm">
            <input type="radio" name="insertCells" checked={pick === k} onChange={() => setPick(k)} autoFocus={pick === k} />{label}
          </label>
        ))}
      </div>
    </Modal>
  );
}

export function UnhideSheetsDialog({ onClose }: { onClose: () => void }) {
  const sheets = useStore(s => s.wb.sheets);
  const hidden = sheets.filter(x => x.hidden);
  const [picked, setPicked] = useState<Set<string>>(() => new Set(hidden.slice(0, 1).map(h => h.id)));
  const toggle = (id: string) => setPicked(p => { const n = new Set(p); if (n.has(id)) n.delete(id); else n.add(id); return n; });
  const run = () => { const s = useStore.getState(); for (const id of picked) s.hideSheet(id, false); onClose(); };
  return (
    <Modal title="Unhide sheets" onClose={onClose} width={400}
      footer={<><Btn variant="ghost" className="mr-auto" disabled={!hidden.length} onClick={() => setPicked(new Set(hidden.map(h => h.id)))}>Select all</Btn><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!picked.size} onClick={run}>Unhide</Btn></>}>
      {!hidden.length ? <p className="text-sm text-slate-600">No sheets are hidden.</p> : (
        <div className="max-h-72 overflow-auto rounded border border-slate-200">
          {hidden.map(h => (
            <label key={h.id} className={cx('flex cursor-pointer items-center gap-2 px-3 py-1.5 text-sm', picked.has(h.id) ? 'bg-blue-50' : 'hover:bg-slate-50')} onDoubleClick={() => { useStore.getState().hideSheet(h.id, false); onClose(); }}>
              <input type="checkbox" checked={picked.has(h.id)} onChange={() => toggle(h.id)} />
              {h.tabColor && <span className="h-3 w-3 rounded-sm" style={{ background: h.tabColor }} />}
              {h.name}
            </label>
          ))}
        </div>
      )}
    </Modal>
  );
}

// ── Data validation alerts (Warning and Information) ─────────────────────

interface DvAlert { style: 'warning' | 'information'; title?: string; message: string; sheetId: string; r: number; c: number; text: string }

export function ValidationAlertHost() {
  const [alert, setAlert] = useState<DvAlert | null>(null);
  useEffect(() => {
    const h = (e: Event) => setAlert((e as CustomEvent<DvAlert>).detail);
    window.addEventListener('meebi:dv-alert', h);
    return () => window.removeEventListener('meebi:dv-alert', h);
  }, []);
  if (!alert) return null;
  const done = () => { setAlert(null); requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:focus-grid'))); };
  const takeBack = () => { useStore.getState().undo(); done(); };
  const retry = () => {
    const a = alert;
    useStore.getState().undo();
    const s = useStore.getState();
    s.setActiveSheet(a.sheetId);
    s.select(a.sheetId, { r: a.r, c: a.c });
    setAlert(null);
    requestAnimationFrame(() => useEdit.getState().start(a.sheetId, a.r, a.c, a.text, 'edit'));
  };
  const warn = alert.style === 'warning';
  return (
    <Modal title={alert.title || (warn ? 'Check this entry' : 'About this entry')} onClose={done} width={420}
      footer={warn
        ? <><Btn onClick={takeBack}>Cancel</Btn><Btn onClick={retry}>No, edit it</Btn><Btn variant="primary" autoFocus onClick={done}>Yes, keep it</Btn></>
        : <><Btn onClick={takeBack}>Cancel</Btn><Btn variant="primary" autoFocus onClick={done}>OK</Btn></>}>
      <div className="flex gap-3">
        {warn ? <AlertTriangle className="h-6 w-6 shrink-0 text-amber-500" /> : <Info className="h-6 w-6 shrink-0 text-blue-500" />}
        <div className="text-sm text-slate-700">
          <p>{alert.message}</p>
          {warn && <p className="mt-2 text-slate-500">Keep it anyway?</p>}
        </div>
      </div>
    </Modal>
  );
}

/** The Stop alert icon for toasts or messages elsewhere. */
export const StopIcon = AlertOctagon;

// ── Notes and comments on the grid ───────────────────────────────────────

/** A floating card next to a cell: the yellow note, or a comment thread. Positioned in client pixels. */
export function CellCard({ sheetId, r, c, at, compose, onClose, pinned, onPin }: {
  sheetId: string; r: number; c: number; at: { left: number; top: number };
  compose?: boolean; pinned?: boolean; onClose: () => void; onPin?: () => void;
}) {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === sheetId));
  const note = sheet?.notes?.[cellKey(r, c)];
  const thread = sheet?.comments?.[cellKey(r, c)];
  const ref = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState(at);
  useEffect(() => {
    // keep the card on screen
    const el = ref.current;
    if (!el) return;
    const w = el.offsetWidth, h = el.offsetHeight;
    setPos({ left: Math.max(8, Math.min(at.left, window.innerWidth - w - 8)), top: Math.max(8, Math.min(at.top, window.innerHeight - h - 8)) });
  }, [at.left, at.top, thread?.replies.length, note]);
  useEffect(() => {
    if (!pinned) return;
    const down = (e: MouseEvent) => { if (!ref.current?.contains(e.target as Node)) onClose(); };
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose(); };
    const t = setTimeout(() => window.addEventListener('mousedown', down));
    window.addEventListener('keydown', key);
    return () => { clearTimeout(t); window.removeEventListener('mousedown', down); window.removeEventListener('keydown', key); };
  }, [pinned, onClose]);
  if (!sheet) return null;
  const body = thread || compose
    ? <CommentThreadView sheetId={sheetId} r={r} c={c} thread={thread} compose={!!compose} pinned={!!pinned} onPin={onPin} onClose={onClose} />
    : note !== undefined
      ? <div className="max-w-[260px] whitespace-pre-wrap break-words border border-amber-300 bg-amber-50 px-2.5 py-2 text-[12px] leading-snug text-slate-800 shadow-md"><div className="mb-0.5 flex items-center gap-1 text-[10px] font-semibold uppercase tracking-wide text-amber-700"><StickyNote className="h-3 w-3" />Note</div>{note}</div>
      : null;
  if (!body) return null;
  return createPortal(
    <div ref={ref} data-noselect className="fixed z-[70]" style={{ left: pos.left, top: pos.top }} onMouseDown={e => e.stopPropagation()}
      onMouseEnter={() => window.dispatchEvent(new Event('meebi:card-hover'))}>
      {body}
    </div>,
    document.body,
  );
}

const when = (at: number) => {
  const d = new Date(at), now = new Date();
  const two = (n: number) => String(n).padStart(2, '0');
  const time = `${two(d.getHours())}:${two(d.getMinutes())}`;
  return d.toDateString() === now.toDateString() ? `Today ${time}` : `${two(d.getDate())}-${two(d.getMonth() + 1)}-${d.getFullYear()} ${time}`;
};
const initials = (name: string) => name.split(/\s+/).filter(Boolean).slice(0, 2).map(x => x[0]!.toUpperCase()).join('') || '?';
const hue = (name: string) => [...name].reduce((h, ch) => (h * 31 + ch.charCodeAt(0)) % 360, 7);

function CommentThreadView({ sheetId, r, c, thread, compose, pinned, onPin, onClose }: {
  sheetId: string; r: number; c: number; thread?: CommentThread; compose: boolean; pinned: boolean; onPin?: () => void; onClose: () => void;
}) {
  const [draft, setDraft] = useState('');
  const [author, setAuthor] = useState(commentAuthor());
  const [askName, setAskName] = useState(author === 'You');
  const [editing, setEditing] = useState<string | null>(null);
  const [editText, setEditText] = useState('');
  const [menu, setMenu] = useState<{ x: number; y: number; id: string } | null>(null);
  const [assignMenu, setAssignMenu] = useState<{ x: number; y: number } | null>(null);
  const [assignTo, setAssignTo] = useState('');
  const wb = useStore(x => x.wb);
  const people = useMemo(() => commentPeople(wb), [wb]);
  const mentioned = useMemo(() => findMentions(draft, people), [draft, people]);
  const s = useStore.getState;
  const send = () => {
    if (!draft.trim()) return;
    if (askName && author.trim() && author.trim() !== 'You') setCommentAuthor(author);
    const assign = assignTo && mentioned.some(m => m.toLowerCase() === assignTo.toLowerCase()) ? assignTo : undefined;
    if (thread) s().replyComment(sheetId, r, c, draft, { assign }); else s().addComment(sheetId, r, c, draft, { assign });
    setDraft(''); setAskName(false); setAssignTo('');
  };
  const assignOther = async () => {
    const who = await askText('Assign this comment to', thread?.assignee ?? '', 'Type a name. It is kept with the comment in this workbook and in the .xlsx file.');
    if (who?.trim()) s().assignComment(sheetId, r, c, who.trim());
  };
  const resolved = !!thread?.resolved;
  return (
    <div className={cx('w-[300px] rounded-lg border bg-white text-[13px] shadow-xl', resolved ? 'border-slate-200' : 'border-violet-300')} onMouseDown={() => { if (!pinned) onPin?.(); }}>
      <div className={cx('flex items-center gap-1 rounded-t-lg border-b px-2.5 py-1.5', resolved ? 'border-slate-100 bg-slate-50' : 'border-violet-100 bg-violet-50')}>
        <MessageSquare className={cx('h-3.5 w-3.5', resolved ? 'text-slate-400' : 'text-violet-600')} />
        <span className="text-xs font-semibold text-slate-700">{thread ? `Comment on ${cellName(r, c)}` : `New comment on ${cellName(r, c)}`}</span>
        {resolved && <span className="ml-1 rounded bg-slate-200 px-1.5 text-[10px] text-slate-600">Resolved</span>}
        <span className="flex-1" />
        {thread && (
          <button type="button" title={resolved ? 'Reopen' : 'Resolve'} className="rounded p-1 text-slate-500 hover:bg-white hover:text-green-700"
            onClick={() => s().resolveComment(sheetId, r, c, !resolved)}>{resolved ? <RotateCcw className="h-3.5 w-3.5" /> : <CheckCircle2 className="h-3.5 w-3.5" />}</button>
        )}
        {thread && (
          <button type="button" title={thread.assignee ? `Assigned to ${thread.assignee}` : 'Assign to…'} aria-label="Assign to" className="rounded p-1 text-slate-500 hover:bg-white hover:text-violet-700"
            onClick={e => setAssignMenu({ x: e.clientX, y: e.clientY })}><UserPlus className="h-3.5 w-3.5" /></button>
        )}
        {thread && <button type="button" title="Delete thread" className="rounded p-1 text-slate-500 hover:bg-white hover:text-red-600" onClick={() => { s().deleteComment(sheetId, r, c); onClose(); }}><Trash2 className="h-3.5 w-3.5" /></button>}
        <button type="button" title="Close" className="rounded p-1 text-slate-500 hover:bg-white" onClick={onClose}><X className="h-3.5 w-3.5" /></button>
      </div>
      {thread?.assignee && (
        <div className="flex items-center gap-1 border-b border-slate-100 px-2.5 py-1 text-[11px] text-slate-600">
          <UserCheck className="h-3 w-3 text-violet-600" />Assigned to <b className="font-semibold text-slate-800">{thread.assignee}</b>
          <button type="button" className="ml-auto text-[11px] text-slate-400 hover:text-red-600" onClick={() => s().assignComment(sheetId, r, c, null)}>Unassign</button>
        </div>
      )}
      {thread && (
        <div className={cx('max-h-72 space-y-2.5 overflow-auto px-2.5 py-2', resolved && 'opacity-70')}>
          {thread.replies.map(rp => (
            <div key={rp.id} className="group flex gap-2">
              <span className="flex h-6 w-6 shrink-0 items-center justify-center rounded-full text-[10px] font-semibold text-white" style={{ background: `hsl(${hue(rp.author)} 55% 45%)` }}>{initials(rp.author)}</span>
              <div className="min-w-0 flex-1">
                <div className="flex items-baseline gap-1.5">
                  <span className="truncate text-xs font-semibold text-slate-800">{rp.author}</span>
                  <span className="shrink-0 text-[10px] text-slate-400">{when(rp.at)}</span>
                  <button type="button" aria-label="Reply options" className="ml-auto rounded p-0.5 text-slate-400 opacity-0 hover:bg-slate-100 group-hover:opacity-100" onClick={e => setMenu({ x: e.clientX, y: e.clientY, id: rp.id })}><MoreHorizontal className="h-3.5 w-3.5" /></button>
                </div>
                {editing === rp.id ? (
                  <div className="mt-1">
                    <MentionArea autoFocus rows={2} value={editText} onChange={setEditText} people={people} className="w-full rounded border border-slate-300 p-1 text-[13px] focus:border-violet-500 focus:outline-none"
                      onSubmit={() => { s().editComment(sheetId, r, c, rp.id, editText); setEditing(null); }} onEscape={() => setEditing(null)} />
                    <div className="mt-1 flex justify-end gap-1"><Btn size="sm" onClick={() => setEditing(null)}>Cancel</Btn><Btn size="sm" variant="primary" onClick={() => { s().editComment(sheetId, r, c, rp.id, editText); setEditing(null); }}>Save</Btn></div>
                  </div>
                ) : <p className="whitespace-pre-wrap break-words text-slate-700"><MentionText text={rp.text} mentions={rp.mentions} /></p>}
              </div>
            </div>
          ))}
        </div>
      )}
      {(pinned || compose || !thread) && (
        <div className="border-t border-slate-100 px-2.5 py-2">
          {askName && <input value={author === 'You' ? '' : author} onChange={e => setAuthor(e.target.value)} placeholder="Your name (shown on comments)" onKeyDown={e => e.stopPropagation()}
            className="mb-1.5 h-7 w-full rounded border border-slate-300 px-2 text-xs focus:border-violet-500 focus:outline-none" />}
          <div className="flex items-end gap-1.5">
            <MentionArea autoFocus={compose || pinned} rows={2} value={draft} onChange={setDraft} people={people} placeholder={thread ? 'Reply… (@ to mention someone)' : 'Start a conversation… (@ to mention someone)'}
              onSubmit={send} onEscape={onClose} wrapClassName="flex-1"
              className="min-h-[38px] w-full resize-none rounded border border-slate-300 p-1.5 text-[13px] focus:border-violet-500 focus:outline-none" />
            <button type="button" title="Post (Ctrl+Enter)" disabled={!draft.trim()} onClick={send} className="flex h-8 w-8 items-center justify-center rounded bg-violet-600 text-white hover:bg-violet-700 disabled:opacity-40"><Send className="h-3.5 w-3.5" /></button>
          </div>
          {mentioned.length > 0 && (
            <div className="mt-1.5 flex items-center gap-1.5 text-xs text-slate-600">
              <Checkbox checked={!!assignTo && mentioned.some(m => m.toLowerCase() === assignTo.toLowerCase())} onChange={b => setAssignTo(b ? mentioned[0] : '')} label="Assign to" />
              {mentioned.length > 1
                ? <select aria-label="Assign to" value={mentioned.find(m => m.toLowerCase() === assignTo.toLowerCase()) ?? mentioned[0]} onChange={e => setAssignTo(e.target.value)} className="h-6 rounded border border-slate-300 px-1 text-xs">{mentioned.map(m => <option key={m} value={m}>{m}</option>)}</select>
                : <b className="font-semibold text-slate-800">{mentioned[0]}</b>}
            </div>
          )}
        </div>
      )}
      {!pinned && thread && <div className="border-t border-slate-100 px-2.5 py-1 text-[11px] text-slate-400">Click to reply</div>}
      {assignMenu && thread && <ContextMenu x={assignMenu.x} y={assignMenu.y} onClose={() => setAssignMenu(null)} items={[
        { header: 'Assign to' },
        ...people.map(p => ({ label: p, checked: thread.assignee?.toLowerCase() === p.toLowerCase(), onClick: () => s().assignComment(sheetId, r, c, p) })),
        { label: 'Someone else…', onClick: () => { void assignOther(); } },
        ...(thread.assignee ? [{ divider: true } as MenuItem, { label: 'Unassign', onClick: () => s().assignComment(sheetId, r, c, null) }] : []),
      ]} />}
      {menu && <ContextMenu x={menu.x} y={menu.y} onClose={() => setMenu(null)} items={[
        { label: 'Edit', onClick: () => { const rp = thread?.replies.find(x => x.id === menu.id); setEditText(rp?.text ?? ''); setEditing(menu.id); } },
        { label: thread?.replies[0]?.id === menu.id ? 'Delete thread' : 'Delete reply', danger: true, onClick: () => { const first = thread?.replies[0]?.id === menu.id; s().deleteCommentReply(sheetId, r, c, menu.id); if (first) onClose(); } },
      ]} />}
    </div>
  );
}

/** Comment text with its @mentions picked out. */
function MentionText({ text, mentions }: { text: string; mentions?: string[] }) {
  const spans = mentions?.length ? mentionSpans(text, mentions) : [];
  if (!spans.length) return <>{text}</>;
  const out: React.ReactNode[] = [];
  let at = 0;
  spans.forEach((sp, i) => {
    if (sp.start > at) out.push(text.slice(at, sp.start));
    out.push(<span key={i} className="rounded bg-violet-50 px-0.5 font-medium text-violet-700">{text.slice(sp.start, sp.start + sp.length)}</span>);
    at = sp.start + sp.length;
  });
  out.push(text.slice(at));
  return <>{out}</>;
}

/**
 * A comment box that offers people after "@": everyone already in the workbook's comments,
 * and the name being typed (a new person). Up and Down pick, Enter or Tab puts the name in.
 */
export function MentionArea({ value, onChange, onSubmit, onEscape, people, placeholder, autoFocus, rows = 2, className, wrapClassName }: {
  value: string; onChange: (v: string) => void; onSubmit: () => void; onEscape: () => void; people: string[];
  placeholder?: string; autoFocus?: boolean; rows?: number; className?: string; wrapClassName?: string;
}) {
  const ref = useRef<HTMLTextAreaElement>(null);
  const [q, setQ] = useState<{ start: number; query: string } | null>(null);
  const [hi, setHi] = useState(0);
  const matches = q ? matchPeople(people, q.query) : [];
  const typed = q?.query.trim() ?? '';
  const options = typed && !matches.some(m => m.toLowerCase() === typed.toLowerCase()) ? [...matches, typed] : matches;
  const pick = (name: string) => {
    const el = ref.current;
    if (!el || !q) return;
    const res = insertMention(value, q.start, el.selectionStart ?? value.length, name);
    onChange(res.text);
    setQ(null);
    requestAnimationFrame(() => { el.focus(); el.setSelectionRange(res.caret, res.caret); });
  };
  return (
    <div className={cx('relative', wrapClassName)}>
      <textarea ref={ref} autoFocus={autoFocus} rows={rows} value={value} placeholder={placeholder} className={className} aria-autocomplete="list"
        onChange={e => { onChange(e.target.value); setQ(mentionQuery(e.target.value, e.target.selectionStart ?? e.target.value.length)); setHi(0); }}
        onBlur={() => setTimeout(() => setQ(null), 150)}
        onKeyDown={e => {
          e.stopPropagation();
          if (q && options.length) {
            if (e.key === 'ArrowDown') { e.preventDefault(); setHi(h => (h + 1) % options.length); return; }
            if (e.key === 'ArrowUp') { e.preventDefault(); setHi(h => (h - 1 + options.length) % options.length); return; }
            if ((e.key === 'Enter' && !e.ctrlKey && !e.metaKey) || e.key === 'Tab') { e.preventDefault(); pick(options[Math.min(hi, options.length - 1)]); return; }
            if (e.key === 'Escape') { e.preventDefault(); setQ(null); return; }
          }
          if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) onSubmit();
          if (e.key === 'Escape') onEscape();
        }} />
      {q && options.length > 0 && (
        <div role="listbox" aria-label="People" className="absolute left-0 top-full z-10 mt-0.5 max-h-44 w-full overflow-auto rounded border border-slate-200 bg-white py-0.5 text-xs shadow-lg">
          {options.map((p, i) => (
            <button type="button" role="option" aria-selected={i === hi} key={p + i} onMouseDown={e => { e.preventDefault(); pick(p); }}
              className={cx('flex w-full items-center gap-1.5 px-2 py-1 text-left', i === hi ? 'bg-violet-50 text-violet-800' : 'text-slate-700 hover:bg-slate-50')}>
              <span className="flex h-4 w-4 shrink-0 items-center justify-center rounded-full text-[8px] font-semibold text-white" style={{ background: `hsl(${hue(p)} 55% 45%)` }}>{initials(p)}</span>
              {matches.includes(p) ? p : <span>Mention <b>{p}</b> (new)</span>}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

/** Every comment in the workbook, with jump-to, resolve and a filter for open ones. */
export function CommentsDialog({ onClose }: { onClose: () => void }) {
  const sheets = useStore(s => s.wb.sheets);
  const [showResolved, setShowResolved] = useState(true);
  const [who, setWho] = useState<'all' | 'me' | 'unassigned'>('all');
  const me = commentAuthor();
  const all = sheets.flatMap(sh => Object.entries(sh.comments ?? {}).map(([k, th]) => { const [r, c] = k.split(':').map(Number); return { sh, r, c, th }; }))
    .filter(x => showResolved || !x.th.resolved)
    .filter(x => who === 'all' || (who === 'me' ? needsMe(x.th, me) : !x.th.assignee))
    .sort((a, b) => sheets.indexOf(a.sh) - sheets.indexOf(b.sh) || a.r - b.r || a.c - b.c);
  const notes = sheets.reduce((n, sh) => n + Object.keys(sh.notes ?? {}).length, 0);
  const go = (sid: string, r: number, c: number) => {
    const s = useStore.getState();
    if (s.activeSheetId !== sid) s.setActiveSheet(sid);
    s.select(sid, { r, c });
    onClose();
    requestAnimationFrame(() => { window.dispatchEvent(new Event('meebi:reveal')); window.dispatchEvent(new CustomEvent('meebi:open-comment', { detail: { r, c } })); });
  };
  return (
    <Modal title="Comments" onClose={onClose} width={560} footer={<Btn onClick={onClose}>Close</Btn>}>
      <div className="mb-2 flex items-center gap-3 text-xs text-slate-500">
        <span>{all.length} comment thread{all.length === 1 ? '' : 's'}{notes ? `, ${notes} note${notes === 1 ? '' : 's'}` : ''}</span>
        <span className="flex-1" />
        <Select value={who} onChange={v => setWho(v as typeof who)} options={[{ value: 'all', label: 'Everyone' }, { value: 'me', label: me === 'You' ? 'For me (set your name first)' : `For me (${me}): assigned or @mentioned` }, { value: 'unassigned', label: 'Not assigned' }]} />
        <Checkbox checked={showResolved} onChange={setShowResolved} label="Show resolved" />
      </div>
      {!all.length ? <p className="text-sm text-slate-600">No comments yet. Right-click a cell and choose New comment, or press Ctrl+Alt+M.</p> : (
        <div className="max-h-[420px] space-y-2 overflow-auto">
          {all.map(({ sh, r, c, th }) => (
            <div role="button" tabIndex={0} key={sh.id + r + ':' + c} onClick={() => go(sh.id, r, c)} onKeyDown={e => { if (e.key === 'Enter') go(sh.id, r, c); }} className={cx('block w-full cursor-pointer rounded border px-3 py-2 text-left hover:border-violet-300 hover:bg-violet-50/40', th.resolved ? 'border-slate-200 opacity-70' : 'border-slate-200')}>
              <div className="mb-0.5 flex items-center gap-2 text-xs text-slate-500">
                <span className="font-mono">{sh.name}!{cellName(r, c)}</span>
                {th.resolved && <span className="flex items-center gap-0.5 text-green-700"><Check className="h-3 w-3" />Resolved</span>}
                {th.assignee && <span className="flex items-center gap-0.5 text-violet-700"><UserCheck className="h-3 w-3" />{th.assignee}</span>}
                <span className="ml-auto">{th.replies.length} message{th.replies.length === 1 ? '' : 's'}</span>
                <button type="button" className="rounded px-1 text-[11px] text-slate-500 hover:bg-white hover:text-green-700" onClick={e => { e.stopPropagation(); useStore.getState().resolveComment(sh.id, r, c, !th.resolved); }}>{th.resolved ? 'Reopen' : 'Resolve'}</button>
              </div>
              <div className="truncate text-sm text-slate-800"><b className="font-semibold">{th.replies[0]?.author}:</b> {th.replies[0]?.text}</div>
              {th.replies.length > 1 && <div className="truncate text-xs text-slate-500">Latest: {th.replies[th.replies.length - 1].author}: {th.replies[th.replies.length - 1].text}</div>}
            </div>
          ))}
        </div>
      )}
    </Modal>
  );
}

// ── Auto Fill options ────────────────────────────────────────────────────

/** The choices offered after a fill-handle drag (right-drag menu or the options button). */
export function fillMenuItems(sheetId: string, src: Range, dest: Range, onPick: (m: FillMode) => void, current?: FillMode): MenuItem[] {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === sheetId);
  if (!sheet) return [];
  const vals = [];
  let isDate = false;
  for (let r = src.r1; r <= src.r2; r++) for (let c = src.c1; c <= src.c2; c++) { vals.push(getRaw(sheet, r, c)); if (isDateFormat(getStyle(sheet, r, c)?.nf)) isDate = true; }
  void dest;
  const modes = fillModesFor(vals, isDate);
  const items: MenuItem[] = modes.map(m => ({ label: FILL_MODE_LABELS[m], icon: current === m ? <Check className="h-4 w-4" /> : undefined, onClick: () => onPick(m) }));
  items.push({ divider: true }, { label: 'Flash Fill', shortcut: 'Ctrl+E', onClick: () => { const n = s.flashFill(sheetId, dest.r1, dest.c1); if (n < 0) return; s.toast(n ? `Flash Fill filled ${n} cells.` : 'Flash Fill needs one or two examples typed next to your data.', n ? 'success' : 'info'); } });
  return items;
}

export function useCloseOn(event: string, fn: () => void) {
  useEffect(() => { window.addEventListener(event, fn); return () => window.removeEventListener(event, fn); }, [event, fn]);
}

export function openPasteSpecial() { useUi.getState().open('pasteSpecial'); }
