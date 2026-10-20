// The app's own helpers: the searchable help centre, the keyboard shortcuts sheet, the undo
// history panel and the first-run guided tour. AppHelpers starts the automation watcher and puts
// F1 and Ctrl + / on the shortcuts sheet.

import { Fragment, useEffect, useLayoutEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import { Search, Play, Keyboard, History as HistoryIcon, Undo2, Redo2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi, type DialogKind } from '../../store/ui';
import { Modal, Btn, cx, portalShield } from '../common';
import { HELP_TOPICS, searchHelp, type HelpTopic } from '../../engine/helpTopics';
import { SHORTCUTS } from '../grid/Dialogs';
import { initA11y } from './a11y';
import { startAutomationWatch } from '../../macros/automationWatch';
import { runMacro } from '../../macros/runtime';
import { translateEnglish } from '../../macros/english';
import { AutomationsDialog } from '../insights/AutomationsManager';
import { ModelExtrasDialog } from '../data/ModelExtras';
import { WhatsNewDialog } from './whatsNew';

/** Run a help example through the English macro path, like typing it in Macros > English. */
async function trySay(say: string) {
  const s = useStore.getState();
  const p = translateEnglish(say, s.wb.sheets.map(x => x.name));
  if (!p.steps.length) { useUi.getState().open('macros', { english: say }); return; }
  const r = await runMacro({ name: say, code: p.code });
  if (!r.ok) s.toast(r.error ?? 'That did not work here', 'error');
}

export function HelpDialog({ onClose, initial = '' }: { onClose: () => void; initial?: string }) {
  const [q, setQ] = useState(initial);
  const hits = useMemo(() => searchHelp(q), [q]);
  const [pick, setPick] = useState<string | null>(null);
  const topic = HELP_TOPICS.find(t => t.id === pick) ?? hits[0];
  return (
    <Modal title="Help" onClose={onClose} width={820}>
      <label className="mb-3 flex items-center gap-2 rounded-md border border-slate-300 px-2 focus-within:ring-2 focus-within:ring-blue-500/40">
        <Search className="h-4 w-4 text-slate-400" aria-hidden />
        <input autoFocus value={q} onChange={e => { setQ(e.target.value); setPick(null); }} placeholder="Search the help, e.g. how do I drill down" aria-label="Search the help" className="h-9 flex-1 bg-transparent text-sm focus:outline-none" />
      </label>
      <div className="grid gap-4 sm:grid-cols-[260px_1fr]">
        <ul className="max-h-[55vh] overflow-auto rounded-md border border-slate-200" aria-label="Help topics">
          {hits.length === 0 && <li className="p-3 text-sm text-slate-500">Nothing matches. Try fewer words, or ask the data with Ctrl + Shift + P.</li>}
          {hits.map(t => (
            <li key={t.id}>
              <button type="button" onClick={() => setPick(t.id)} aria-current={topic?.id === t.id}
                className={cx('block w-full border-b border-slate-100 px-3 py-2 text-left text-sm hover:bg-slate-50', topic?.id === t.id && 'bg-blue-50 text-blue-800')}>
                <span className="block font-medium">{t.title}</span><span className="text-xs text-slate-500">{t.area}</span>
              </button>
            </li>
          ))}
        </ul>
        {topic && <TopicView t={topic} onClose={onClose} />}
      </div>
    </Modal>
  );
}

function TopicView({ t, onClose }: { t: HelpTopic; onClose: () => void }) {
  return (
    <article className="min-w-0 text-sm text-slate-700">
      <h3 className="mb-2 text-base font-semibold text-slate-900">{t.title}</h3>
      <ol className="mb-3 list-decimal space-y-1 pl-5">{t.steps.map((s, i) => <li key={i}>{s}</li>)}</ol>
      {t.keys && <p className="mb-3"><span className="text-slate-500">Shortcut: </span><kbd className="rounded border border-slate-300 bg-slate-50 px-1.5 font-mono text-xs">{t.keys}</kbd></p>}
      {!!t.say?.length && (
        <div className="mb-3">
          <div className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">Say it in plain English</div>
          <ul className="space-y-1">
            {t.say.map(s => (
              <li key={s} className="flex items-center gap-2">
                <code className="flex-1 rounded bg-slate-50 px-2 py-1 text-xs">{s}</code>
                <Btn size="sm" onClick={() => { onClose(); void trySay(s); }} title="Run this sentence on your workbook"><Play className="h-3.5 w-3.5" />Try</Btn>
              </li>
            ))}
          </ul>
        </div>
      )}
      {t.open && <Btn variant="primary" size="sm" onClick={() => useUi.getState().open(t.open as DialogKind)}>Open {t.title.toLowerCase()}</Btn>}
    </article>
  );
}

/** Shortcuts the app adds on top of the grid's own. */
const APP_SHORTCUTS: [string, string][] = [
  ['F1 / Ctrl + /', 'This list of shortcuts'], ['Ctrl + Shift + P', 'Search, run a command or ask a question'],
  ['Ctrl + R', 'Find and replace'], ['Ctrl + Shift + R', 'Recalculate and refresh workbook'],
  ['Ctrl + Alt + H / D', 'Bulk apply styling to headers or data cells (add Shift for all sheets)'],
  ['Tab / Shift + Tab', 'Move between controls (it stays inside an open dialog)'], ['Arrow keys in a menu', 'Move between menu items; Enter picks one'], ['Esc', 'Close a menu or a dialog'],
];

export function ShortcutsSheet({ onClose }: { onClose: () => void }) {
  const [q, setQ] = useState('');
  const all = [...APP_SHORTCUTS, ...SHORTCUTS];
  const list = all.filter(([k, d]) => !q.trim() || q.toLowerCase().split(/\s+/).every(w => `${k} ${d}`.toLowerCase().includes(w)));
  return (
    <Modal title="Keyboard shortcuts" onClose={onClose} width={600}>
      <label className="mb-3 flex items-center gap-2 rounded-md border border-slate-300 px-2">
        <Keyboard className="h-4 w-4 text-slate-400" aria-hidden />
        <input autoFocus value={q} onChange={e => setQ(e.target.value)} placeholder="Find a shortcut, e.g. filter" aria-label="Find a shortcut" className="h-8 flex-1 bg-transparent text-sm focus:outline-none" />
      </label>
      <div className="grid grid-cols-[200px_1fr] gap-x-4 gap-y-1.5 text-sm">
        {list.map(([k, d]) => (
          <Fragment key={k + d}><kbd className="rounded border border-slate-300 bg-slate-50 px-2 py-0.5 text-center font-mono text-xs text-slate-700">{k}</kbd><span className="text-slate-600">{d}</span></Fragment>
        ))}
        {!list.length && <p className="col-span-2 text-slate-500">No shortcut matches.</p>}
      </div>
    </Modal>
  );
}

/** Every step that can be undone, newest first. Click one to go back to just before it. */
export function HistoryPanel({ onClose }: { onClose: () => void }) {
  const undo = useStore(s => s.undoStack);
  const redo = useStore(s => s.redoStack);
  const back = (n: number) => { for (let i = 0; i < n; i++) useStore.getState().undo(); };
  const forward = (n: number) => { for (let i = 0; i < n; i++) useStore.getState().redo(); };
  return (
    <Modal title="Undo history" onClose={onClose} width={480}>
      <p className="mb-2 text-xs text-slate-500">Click a step to undo it and everything after it. Steps you undid stay below, so you can redo them.</p>
      <ol className="max-h-[60vh] overflow-auto rounded-md border border-slate-200 text-sm" aria-label="Steps">
        {[...redo].map((e, i) => ({ e, n: redo.length - i })).map(({ e, n }) => (
          <li key={`r${n}`}><button type="button" onClick={() => forward(n)} className="flex w-full items-center gap-2 border-b border-slate-100 px-3 py-1.5 text-left text-slate-400 hover:bg-slate-50"><Redo2 className="h-3.5 w-3.5" />{e.label}<span className="ml-auto text-xs">redo</span></button></li>
        ))}
        <li className="flex items-center gap-2 border-b border-slate-100 bg-blue-50 px-3 py-1.5 font-medium text-blue-800"><HistoryIcon className="h-3.5 w-3.5" />Now</li>
        {[...undo].reverse().map((e, i) => (
          <li key={`u${i}`}><button type="button" onClick={() => back(i + 1)} className="flex w-full items-center gap-2 border-b border-slate-100 px-3 py-1.5 text-left hover:bg-slate-50"><Undo2 className="h-3.5 w-3.5 text-slate-400" />{e.label}</button></li>
        ))}
        {!undo.length && <li className="px-3 py-2 text-slate-500">Nothing to undo yet.</li>}
      </ol>
    </Modal>
  );
}

// The guided tour

const TOUR_KEY = 'meebi.tourDone';
interface TourStep { target?: string; title: string; text: string }
const TOUR: TourStep[] = [
  { title: 'Welcome to MeeBI', text: 'A quick look around: sheets, the data model, reports and automation. It takes a minute, and you can skip it.' },
  { target: 'nav[aria-label="Views"]', title: 'Four views', text: 'Sheets for cells and formulas, Data for tables, relationships and measures, Pivots, and Analytics for dashboards.' },
  { target: '[role="tablist"][aria-label="Ribbon"]', title: 'The ribbon', text: 'Every tool for the sheet. The Auto tab cleans data and builds dashboards in one click.' },
  { target: 'button[aria-label="Search or ask"]', title: 'Search or ask', text: 'Press Ctrl + Shift + P to find any command, or type a question about your data.' },
  { target: '[aria-label="Help"]', title: 'Help', text: 'The help centre, keyboard shortcuts (F1), undo history and automations are all here. Type what you want in plain English, like "when Status changes to Done, copy the row to Archive".' },
];

export const tourDone = () => { try { return localStorage.getItem(TOUR_KEY) === '1'; } catch { return true; } };
const markTourDone = () => { try { localStorage.setItem(TOUR_KEY, '1'); } catch { /* not remembered in a private window */ } };

export function Tour({ onClose }: { onClose: () => void }) {
  const [i, setI] = useState(0);
  const [rect, setRect] = useState<DOMRect | null>(null);
  const step = TOUR[i];
  useLayoutEffect(() => {
    const el = step.target ? document.querySelector<HTMLElement>(step.target) : null;
    setRect(el && el.getClientRects().length ? el.getBoundingClientRect() : null);
  }, [step]);
  const end = () => { markTourDone(); onClose(); };
  useEffect(() => {
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopPropagation(); end(); } };
    document.addEventListener('keydown', k, true);
    return () => document.removeEventListener('keydown', k, true);
  });
  const last = i === TOUR.length - 1;
  const box = rect
    ? { left: Math.min(Math.max(12, rect.left), window.innerWidth - 332), top: rect.bottom + 12 + 180 > window.innerHeight ? Math.max(12, rect.top - 192) : rect.bottom + 12 }
    : { left: Math.max(12, window.innerWidth / 2 - 160), top: Math.max(12, window.innerHeight / 3) };
  return createPortal(
    <div className="fixed inset-0 z-[1180]" {...portalShield}>
      {rect ? <div className="tour-ring" style={{ left: rect.left - 4, top: rect.top - 4, width: rect.width + 8, height: rect.height + 8 }} /> : <div className="absolute inset-0 bg-slate-900/40" />}
      <div role="dialog" aria-modal="true" aria-label={`Tour, step ${i + 1} of ${TOUR.length}: ${step.title}`} className="absolute z-[1200] w-80 rounded-xl bg-white p-4 shadow-2xl" style={box}>
        <div className="mb-1 text-xs text-slate-500">Step {i + 1} of {TOUR.length}</div>
        <h2 className="mb-1 text-base font-semibold text-slate-900">{step.title}</h2>
        <p className="mb-3 text-sm text-slate-600">{step.text}</p>
        <div className="flex items-center gap-2">
          <Btn size="sm" variant="ghost" onClick={end}>Skip tour</Btn>
          <div className="flex-1" />
          {i > 0 && <Btn size="sm" onClick={() => setI(i - 1)}>Back</Btn>}
          <Btn size="sm" variant="primary" autoFocus onClick={() => (last ? end() : setI(i + 1))}>{last ? 'Done' : 'Next'}</Btn>
        </div>
      </div>
    </div>,
    document.body,
  );
}

/** The dialogs above, by kind. */
export function HelpDialogs() {
  const dialog = useUi(s => s.dialog);
  const close = useUi(s => s.close);
  if (!dialog) return null;
  switch (dialog.kind) {
    case 'help': return <HelpDialog onClose={close} initial={(dialog.payload as { q?: string } | undefined)?.q} />;
    case 'tour': return <Tour onClose={close} />;
    case 'history': return <HistoryPanel onClose={close} />;
    case 'automations': return <AutomationsDialog onClose={close} />;
    case 'modelExtras': return <ModelExtrasDialog onClose={close} />;
    case 'whatsNew': return <WhatsNewDialog onClose={close} />;
    default: return null;
  }
}

/** Starts automations and high contrast, puts F1 and Ctrl + / on the shortcuts, and offers the tour the first time. */
export function AppHelpers() {
  useEffect(() => {
    initA11y();
    const stop = startAutomationWatch();
    const k = (e: KeyboardEvent) => {
      const slash = (e.ctrlKey || e.metaKey) && (e.key === '/' || e.code === 'Slash');
      if (e.key !== 'F1' && !slash) return;
      e.preventDefault(); e.stopPropagation();
      useUi.getState().open('shortcuts');
    };
    window.addEventListener('keydown', k, true);
    // the first time a workbook is open, the tour starts once the screen has drawn
    const t = tourDone() ? 0 : window.setTimeout(() => { if (!useUi.getState().dialog) useUi.getState().open('tour'); }, 900);
    return () => { stop(); window.removeEventListener('keydown', k, true); clearTimeout(t); };
  }, []);
  return null;
}
