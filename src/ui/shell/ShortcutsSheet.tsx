// The keyboard shortcuts sheet (F1 or Ctrl + /): every key in one searchable list. The app's own
// commands come first, and each one's keys can be changed here; the change is kept on this device.

import { Fragment, useEffect, useRef, useState } from 'react';
import { Keyboard, RotateCcw, Pencil, X } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, cx } from '../common';
import { SHORTCUTS } from '../grid/Dialogs';
import {
  APP_COMMANDS, keysFor, formatCombo, isCustomised, resetKeys, setKeys, assignCombo, checkCombo, comboFromEvent,
  keyCapture, useShortcutVersion, type Combo, type KeyProblem, type AppCommandDef,
} from './shortcuts';

/** Fixed keys the app adds on top of the sheet's own (they are not commands that can be moved). */
export const APP_SHORTCUTS: [string, string][] = [
  ['Ctrl + R', 'Find and replace'], ['Ctrl + Shift + R', 'Recalculate and refresh workbook'],
  ['Ctrl + Alt + H / D', 'Bulk apply styling to headers or data cells (add Shift for all sheets)'],
  ['Tab / Shift + Tab', 'Move between controls (it stays inside an open dialog)'],
  ['Arrow keys in a menu', 'Move between menu items; Right opens a submenu, Left closes it; Enter picks one'],
  ['Arrow keys in the views bar', 'Move between Sheets, Data, Pivots, Analytics, Report and Code'],
  ['Esc', 'Close a menu or a dialog'],
];

const matches = (q: string, text: string) => !q.trim() || q.toLowerCase().split(/\s+/).filter(Boolean).every(w => text.toLowerCase().includes(w));

export function ShortcutsSheet({ onClose }: { onClose: () => void }) {
  useShortcutVersion();
  const [q, setQ] = useState('');
  const [editing, setEditing] = useState<string | null>(null);
  const cmds = APP_COMMANDS.filter(c => matches(q, `${c.label} ${c.group} ${keysFor(c.id).map(k => formatCombo(k)).join(' ')} ${keysFor(c.id).join(' ')}`));
  const app = APP_SHORTCUTS.filter(([k, d]) => matches(q, `${k} ${d}`));
  const sheet = SHORTCUTS.filter(([k, d]) => matches(q, `${k} ${d}`));
  const anyCustom = APP_COMMANDS.some(c => isCustomised(c.id));
  return (
    <Modal title="Keyboard shortcuts" onClose={onClose} width={680}
      footer={<>{anyCustom && <Btn onClick={() => resetKeys()}><RotateCcw className="h-3.5 w-3.5" />Reset all to defaults</Btn>}<Btn variant="primary" onClick={onClose}>Done</Btn></>}>
      <label className="mb-3 flex items-center gap-2 rounded-md border border-slate-300 px-2 focus-within:ring-2 focus-within:ring-blue-500/40">
        <Keyboard className="h-4 w-4 text-slate-400" aria-hidden />
        <input autoFocus value={q} onChange={e => setQ(e.target.value)} placeholder="Find a shortcut, e.g. filter" aria-label="Find a shortcut" className="h-8 flex-1 bg-transparent text-sm focus:outline-none" />
      </label>
      <p className="sr-only" role="status" aria-live="polite">{cmds.length + app.length + sheet.length} shortcuts</p>

      {!!cmds.length && (
        <section aria-labelledby="sc-app" className="mb-5">
          <h3 id="sc-app" className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">App commands</h3>
          <p className="mb-2 text-xs text-slate-500">Choose Change to give a command your own keys. They are remembered on this device.</p>
          <ul className="divide-y divide-slate-100 rounded-md border border-slate-200">
            {cmds.map(c => <CommandRow key={c.id} c={c} editing={editing === c.id} onEdit={() => setEditing(c.id)} onDone={() => setEditing(null)} />)}
          </ul>
        </section>
      )}
      <FixedList id="sc-more" title="Moving around the app" rows={app} />
      <FixedList id="sc-sheet" title="In a sheet" rows={sheet} />
      {!cmds.length && !app.length && !sheet.length && <p className="text-sm text-slate-500">No shortcut matches.</p>}
    </Modal>
  );
}

function FixedList({ id, title, rows }: { id: string; title: string; rows: [string, string][] }) {
  if (!rows.length) return null;
  return (
    <section aria-labelledby={id} className="mb-5">
      <h3 id={id} className="mb-2 text-xs font-semibold uppercase tracking-wide text-slate-500">{title}</h3>
      <dl className="grid grid-cols-[minmax(0,200px)_1fr] gap-x-4 gap-y-1.5 text-sm">
        {rows.map(([k, d]) => (
          <Fragment key={k + d}><dt><kbd className="block rounded border border-slate-300 bg-slate-50 px-2 py-0.5 text-center font-mono text-xs text-slate-700">{k}</kbd></dt><dd className="text-slate-600">{d}</dd></Fragment>
        ))}
      </dl>
    </section>
  );
}

function Keys({ keys }: { keys: Combo[] }) {
  if (!keys.length) return <span className="text-xs italic text-slate-400">No shortcut</span>;
  return <span className="flex flex-wrap gap-1">{keys.map(k => <kbd key={k} className="rounded border border-slate-300 bg-slate-50 px-1.5 py-0.5 font-mono text-xs text-slate-700">{formatCombo(k)}</kbd>)}</span>;
}

function CommandRow({ c, editing, onEdit, onDone }: { c: AppCommandDef; editing: boolean; onEdit: () => void; onDone: () => void }) {
  const keys = keysFor(c.id);
  const custom = isCustomised(c.id);
  const row = useRef<HTMLLIElement>(null);
  const wasEditing = useRef(false);
  // focus goes back to Change when the recorder closes, so the keyboard user is where they were
  useEffect(() => { if (wasEditing.current && !editing) row.current?.querySelector<HTMLElement>('[data-change]')?.focus(); wasEditing.current = editing; }, [editing]);
  return (
    <li ref={row} className="px-3 py-2">
      <div className="flex flex-wrap items-center gap-2">
        <span className="min-w-0 flex-1 text-sm text-slate-700">{c.label}{custom && <span className="ml-1.5 rounded bg-blue-50 px-1 text-[10px] font-medium text-blue-700">changed</span>}</span>
        <Keys keys={keys} />
        {!editing && <Btn size="sm" variant="ghost" onClick={onEdit} aria-label={`Change keys for ${c.label}`} data-change=""><Pencil className="h-3.5 w-3.5" />Change</Btn>}
        {!editing && custom && <Btn size="sm" variant="ghost" onClick={() => resetKeys(c.id)} aria-label={`Reset keys for ${c.label}`} title={`Back to ${c.keys.map(k => formatCombo(k)).join(' or ') || 'no shortcut'}`}><RotateCcw className="h-3.5 w-3.5" /></Btn>}
      </div>
      {editing && <Recorder c={c} onDone={onDone} />}
    </li>
  );
}

const NO_MACROS: { name: string; shortcut?: string }[] = [];

/** Listens for the new keys. Tab still moves on (so nobody is stuck here) and Esc cancels. */
function Recorder({ c, onDone }: { c: AppCommandDef; onDone: () => void }) {
  const [combo, setCombo] = useState<Combo | null>(null);
  const [problem, setProblem] = useState<KeyProblem | null>(null);
  const [listening, setListening] = useState(true);
  const box = useRef<HTMLDivElement>(null);
  const macros = useStore(s => s.wb.macros) ?? NO_MACROS;
  useEffect(() => { box.current?.focus(); }, []);
  useEffect(() => {
    if (!listening) return;
    keyCapture.active = true;
    const k = (e: KeyboardEvent) => {
      if (document.activeElement !== box.current) return;
      if (!e.ctrlKey && !e.metaKey && !e.altKey && (e.key === 'Tab' || e.key === 'Escape')) {
        if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); onDone(); }
        return;
      }
      const got = comboFromEvent(e);
      if (!got) return;
      e.preventDefault(); e.stopPropagation();
      setCombo(got);
      setProblem(checkCombo(got, c.id, macros));
    };
    // window capture runs before the dialog's own Escape handler and before every shortcut
    window.addEventListener('keydown', k, true);
    return () => { keyCapture.active = false; window.removeEventListener('keydown', k, true); };
  }, [listening, c.id, macros, onDone]);
  const blocked = problem?.kind === 'blocked';
  const save = (replace: boolean) => {
    if (!combo || blocked) return;
    assignCombo(c.id, combo, replace ? keysFor(c.id)[0] : undefined);
    onDone();
  };
  return (
    <div className="mt-2 rounded-md border border-blue-200 bg-blue-50/50 p-2">
      <div ref={box} tabIndex={0} role="textbox" aria-readonly="true" aria-label={`New keys for ${c.label}. Press the keys now. Escape cancels.`}
        aria-describedby={`sc-msg-${c.id}`} onFocus={() => setListening(true)} onBlur={() => setListening(false)}
        className="flex h-9 items-center justify-center rounded border-2 border-dashed border-blue-300 bg-white px-2 text-sm text-slate-600 focus:border-blue-500 focus:outline-none">
        {combo ? <kbd className="rounded border border-slate-300 bg-slate-50 px-2 font-mono text-sm text-slate-800">{formatCombo(combo)}</kbd> : 'Press the new keys…'}
      </div>
      <p id={`sc-msg-${c.id}`} role="status" aria-live="polite" className={cx('mt-1.5 min-h-[1rem] text-xs', blocked ? 'text-red-700' : problem ? 'text-amber-700' : 'text-slate-500')}>
        {problem?.message ?? (combo ? `${formatCombo(combo)} is free.` : 'Use Ctrl or Alt with a key, or a function key. Esc cancels.')}
      </p>
      <div className="mt-2 flex flex-wrap gap-2">
        <Btn size="sm" variant="primary" disabled={!combo || blocked} onClick={() => save(true)}>{keysFor(c.id).length > 1 ? 'Replace the first key' : 'Save'}</Btn>
        {keysFor(c.id).length > 0 && <Btn size="sm" disabled={!combo || blocked} onClick={() => save(false)}>Add as another key</Btn>}
        {keysFor(c.id).length > 0 && <Btn size="sm" variant="ghost" onClick={() => { setKeys(c.id, []); onDone(); }}><X className="h-3.5 w-3.5" />Remove shortcut</Btn>}
        <Btn size="sm" variant="ghost" onClick={onDone}>Cancel</Btn>
      </div>
    </div>
  );
}
