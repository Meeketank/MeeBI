// Report navigation, like Power BI: buttons (go to a page, apply a bookmark, clear slicers, back,
// open a web address) and the page navigator; the Bookmarks pane; and the Selection pane, which
// lists a page's visuals in layer order to show, hide, rename and reorder them.

import type { ReactNode } from 'react';
import { openExternal } from '../../security/links';
import {
  ArrowLeft, ArrowRight, Home, Bookmark as BookmarkIcon, BookmarkPlus, FilterX, ExternalLink, Info, Eye, EyeOff, ChevronUp, ChevronDown,
  MoreHorizontal, Trash2, Copy, RefreshCw, Pencil, X, BringToFront, SendToBack, Lock, Unlock,
} from 'lucide-react';
import { useStore } from '../../store/store';
import type { Visual, Report, ReportPage, ButtonAction } from '../../engine/types';
import { navigatorPages, resolveButton } from '../../engine/reportOps';
import { askConfirm, askText } from '../ask';
import { Btn, Menu, cx, EditableText, Field, Select, TextInput, Checkbox, type MenuItem } from '../common';
import { DEFAULT_THEME } from '../../engine/reportTheme';

type Fmt = Visual['format'];

const ICONS: Record<NonNullable<Fmt['icon']>, ReactNode> = {
  none: null,
  left: <ArrowLeft className="h-4 w-4" />, right: <ArrowRight className="h-4 w-4" />, home: <Home className="h-4 w-4" />,
  bookmark: <BookmarkIcon className="h-4 w-4" />, clear: <FilterX className="h-4 w-4" />, link: <ExternalLink className="h-4 w-4" />, info: <Info className="h-4 w-4" />,
};
const ICON_LABEL: Record<NonNullable<Fmt['icon']>, string> = { none: 'None', left: 'Back arrow', right: 'Forward arrow', home: 'Home', bookmark: 'Bookmark', clear: 'Clear filters', link: 'Web link', info: 'Information' };
const DEFAULT_ICON: Record<ButtonAction['kind'], Fmt['icon']> = { page: 'right', bookmark: 'bookmark', clearSlicers: 'clear', back: 'left', url: 'link' };

/** The ready-made buttons of the Insert button menu, like Power BI's. */
export const BUTTON_PRESETS: { label: string; format: Partial<Fmt> }[] = [
  { label: 'Blank', format: { text: 'Button' } },
  { label: 'Back', format: { action: { kind: 'back' }, icon: 'left', text: 'Back' } },
  { label: 'Page navigation', format: { action: { kind: 'page' }, icon: 'right' } },
  { label: 'Bookmark', format: { action: { kind: 'bookmark' }, icon: 'bookmark' } },
  { label: 'Clear all slicers', format: { action: { kind: 'clearSlicers' }, icon: 'clear', text: 'Clear all slicers' } },
  { label: 'Web link', format: { action: { kind: 'url' }, icon: 'link', text: 'Open link' } },
  { label: 'Page navigator (a button for every page)', format: { navigator: true } },
];

/** The words on a button: its own text, or what it does. */
export function buttonText(v: Visual, report: Report): string {
  if (v.format.text) return v.format.text;
  const a = v.format.action;
  if (!a) return 'Button';
  if (a.kind === 'page') return report.pages.find(p => p.id === a.target)?.name ?? 'Go to page';
  if (a.kind === 'bookmark') return report.bookmarks?.find(b => b.id === a.target)?.name ?? 'Bookmark';
  return a.kind === 'back' ? 'Back' : a.kind === 'clearSlicers' ? 'Clear all slicers' : 'Open link';
}

/** Follow a button's action; web addresses open in a new tab. */
function follow(action: ButtonAction | undefined) {
  const out = useStore.getState().runButtonAction(action);
  if (out.kind === 'url' && !openExternal(out.url)) useStore.getState().toast('That address was not opened: only web (http/https), email and phone links open from a button.', 'error');
}

/**
 * A button on the canvas. While editing, a click selects it and Ctrl+click follows its action;
 * when presenting, a click follows it.
 */
export function ButtonFrame({ v, report, page, selected, presenting }: { v: Visual; report: Report; page: ReportPage; selected: boolean; presenting: boolean }) {
  const theme = report.theme ?? DEFAULT_THEME;
  const s = useStore.getState;
  const fill = v.format.color ?? theme.accent;
  const size = v.format.fontSize ?? 14;
  const onClick = (e: React.MouseEvent, action: ButtonAction | undefined) => {
    if (!presenting && !(e.ctrlKey || e.metaKey)) return;
    e.stopPropagation();
    follow(action);
  };
  const hint = presenting ? undefined : 'Ctrl+click to follow the action';
  const icon = v.format.icon ?? (v.format.action ? DEFAULT_ICON[v.format.action.kind] : 'none');
  return (
    <div onMouseDown={() => { if (!presenting) s().selectVisual(v.id); }}
      className={cx('group relative flex h-full rounded-lg', !presenting && 'visual-drag cursor-move', selected && 'ring-2 ring-blue-500/60 ring-offset-1')}>
      {v.format.navigator ? (
        <div className={cx('flex h-full w-full gap-1.5', v.layout.w >= v.layout.h ? 'flex-row' : 'flex-col')}>
          {navigatorPages(report).map(p => {
            const on = p.id === page.id;
            return (
              <button type="button" key={p.id} title={hint} onClick={e => onClick(e, { kind: 'page', target: p.id })}
                className={cx('min-w-0 flex-1 truncate rounded-md border px-2 font-medium transition-colors', presenting && 'cursor-pointer')}
                style={{ fontSize: size, background: on ? fill : theme.card, color: on ? '#ffffff' : theme.foreground, borderColor: on ? fill : theme.border }}>
                {p.name}
              </button>
            );
          })}
        </div>
      ) : (
        <button type="button" title={hint} onClick={e => onClick(e, v.format.action)}
          className={cx('flex h-full w-full min-w-0 items-center justify-center gap-2 rounded-lg px-3 font-medium shadow-sm transition-[filter] hover:brightness-110', presenting && 'cursor-pointer')}
          style={{ fontSize: size, background: fill, color: '#ffffff' }}>
          {ICONS[icon ?? 'none']}
          <span className="truncate">{buttonText(v, report)}</span>
        </button>
      )}
      {!presenting && (
        <span className={cx('no-print absolute -right-1 -top-1 flex rounded-md border border-slate-200 bg-white shadow-sm transition-opacity md:opacity-0 md:group-hover:opacity-100', selected && 'md:opacity-100')} onMouseDown={e => e.stopPropagation()}>
          <Menu align="end" trigger={() => <span className="flex rounded p-0.5 text-slate-500 hover:bg-slate-100"><MoreHorizontal className="h-3.5 w-3.5" /></span>} items={[
            { label: 'Follow the action', shortcut: 'Ctrl+click', onClick: () => follow(v.format.navigator ? undefined : v.format.action), disabled: !!v.format.navigator },
            { label: 'Duplicate', icon: <Copy className="h-4 w-4" />, onClick: () => s().addVisual({ ...v, id: undefined as unknown as string, layout: { ...v.layout, y: v.layout.y + v.layout.h } }) },
            { label: 'Hide', icon: <EyeOff className="h-4 w-4" />, onClick: () => s().setVisualHidden(v.id, true) },
            { divider: true },
            { label: 'Delete', icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: () => s().deleteVisual(v.id) },
          ]} />
        </span>
      )}
    </div>
  );
}

/** Format pane section for a button: its words, icon, colour and action. */
export function ButtonFormat({ v, report, fmtUpd }: { v: Visual; report: Report; fmtUpd: (f: Partial<Fmt>, label?: string) => void }) {
  const a = v.format.action;
  const setAction = (next: ButtonAction | undefined) => fmtUpd({ action: next }, 'Button action');
  const pages = report.pages.filter(p => !p.tooltip);
  const marks = report.bookmarks ?? [];
  const out = resolveButton(report, a);
  return (
    <>
      <Checkbox checked={!!v.format.navigator} onChange={b => fmtUpd({ navigator: b || undefined }, 'Page navigator')} label="Page navigator (a button for every page)" className="flex" />
      {v.format.navigator ? (
        <p className="text-[11px] text-slate-500">Shows one button for each page shown when presenting, with the open page picked out. Hidden, tooltip and drill-through pages are left out.</p>
      ) : (
        <>
          <Field label="Text"><TextInput value={v.format.text ?? ''} placeholder={buttonText({ ...v, format: { ...v.format, text: undefined } }, report)} onChange={e => fmtUpd({ text: e.target.value || undefined }, 'Button text')} /></Field>
          <Field label="Icon"><Select value={v.format.icon ?? ''} onChange={val => fmtUpd({ icon: (val || undefined) as Fmt['icon'] }, 'Button icon')} options={[{ value: '', label: 'Automatic' }, ...Object.entries(ICON_LABEL).map(([value, label]) => ({ value, label }))]} /></Field>
          <Field label="Action" hint="Ctrl+click the button to try it while editing; a plain click follows it when presenting.">
            <Select value={a?.kind ?? ''} onChange={val => setAction(val ? { kind: val as ButtonAction['kind'] } : undefined)} options={[
              { value: '', label: 'None' }, { value: 'page', label: 'Go to a page' }, { value: 'bookmark', label: 'Apply a bookmark' },
              { value: 'clearSlicers', label: 'Clear all slicers' }, { value: 'back', label: 'Back (the page before)' }, { value: 'url', label: 'Open a web address' },
            ]} />
          </Field>
          {a?.kind === 'page' && <Field label="Page"><Select value={a.target ?? ''} onChange={val => setAction({ kind: 'page', target: val || undefined })} options={[{ value: '', label: 'Pick a page' }, ...pages.map(p => ({ value: p.id, label: p.name }))]} /></Field>}
          {a?.kind === 'bookmark' && (
            <Field label="Bookmark" hint={marks.length ? undefined : 'Add a bookmark in the Bookmarks pane first.'}>
              <Select value={a.target ?? ''} onChange={val => setAction({ kind: 'bookmark', target: val || undefined })} options={[{ value: '', label: 'Pick a bookmark' }, ...marks.map(b => ({ value: b.id, label: b.name }))]} />
            </Field>
          )}
          {a?.kind === 'url' && <Field label="Web address"><TextInput value={a.target ?? ''} placeholder="https://" onChange={e => setAction({ kind: 'url', target: e.target.value || undefined })} /></Field>}
          {out.kind === 'none' && a && <p className="text-[11px] text-amber-700">{out.why}</p>}
        </>
      )}
      <Field label="Font size"><TextInput type="number" min={8} max={48} value={v.format.fontSize ?? 14} onChange={e => fmtUpd({ fontSize: +e.target.value || undefined })} /></Field>
      <Field group label="Fill colour">
        <div className="flex flex-wrap gap-1">
          {(report.theme ?? DEFAULT_THEME).dataColors.slice(0, 10).map(c => <button type="button" key={c} onClick={() => fmtUpd({ color: c }, 'Button colour')} className={cx('h-6 w-6 rounded border-2', v.format.color === c ? 'border-slate-900' : 'border-transparent')} style={{ background: c }} title={c} />)}
          <button type="button" onClick={() => fmtUpd({ color: undefined }, 'Button colour')} className="h-6 rounded border border-slate-200 px-2 text-[10px] text-slate-500">Theme</button>
        </div>
      </Field>
    </>
  );
}

function PaneHead({ title, onClose }: { title: string; onClose: () => void }) {
  return (
    <div className="flex items-center gap-2 border-b border-slate-200 px-3 py-2">
      <span className="text-xs font-semibold uppercase tracking-wide text-slate-500">{title}</span>
      <div className="flex-1" />
      <button type="button" className="rounded p-1 text-slate-400 hover:bg-slate-100" onClick={onClose} title="Close"><X className="h-4 w-4" /></button>
    </div>
  );
}

/**
 * The Selection pane: the page's visuals with the top layer first. The eye shows or hides a
 * visual (hidden ones are not drawn when presenting); the arrows move it through the layers.
 */
export function SelectionPane({ page, selectedId, nameOf, onClose }: { page: ReportPage; selectedId?: string; nameOf: (v: Visual) => string; onClose: () => void }) {
  const s = useStore.getState;
  const list = [...page.visuals].reverse();
  const anyHidden = page.visuals.some(v => v.hidden);
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <PaneHead title="Selection" onClose={onClose} />
      <div className="flex items-center gap-1 border-b border-slate-200 px-3 py-1.5">
        <Btn size="sm" variant="ghost" disabled={!selectedId} title="Bring to front" onClick={() => selectedId && s().moveVisualLayer(selectedId, 'front')}><BringToFront className="h-3.5 w-3.5" /></Btn>
        <Btn size="sm" variant="ghost" disabled={!selectedId} title="Send to back" onClick={() => selectedId && s().moveVisualLayer(selectedId, 'back')}><SendToBack className="h-3.5 w-3.5" /></Btn>
        <div className="flex-1" />
        <Btn size="sm" variant="ghost" disabled={!anyHidden} onClick={() => s().updatePage(p => ({ ...p, visuals: p.visuals.map(v => (v.hidden ? { ...v, hidden: undefined } : v)) }), 'Show all visuals')}>Show all</Btn>
      </div>
      <div className="min-h-0 flex-1 overflow-auto py-1">
        {!list.length && <p className="px-3 py-2 text-xs text-slate-500">This page has no visuals yet.</p>}
        {list.map((v, i) => (
          <div key={v.id} onClick={() => s().selectVisual(v.id)}
            className={cx('group flex items-center gap-1 px-2 py-1 text-[13px]', v.id === selectedId ? 'bg-blue-50' : 'hover:bg-slate-50', v.hidden && 'text-slate-400')}>
            <EditableText value={nameOf(v)} onChange={n => s().updateVisual(v.id, x => ({ ...x, title: n }), 'Rename visual')} className="min-w-0 flex-1 truncate" inputClassName="min-w-0 flex-1 text-[13px]" />
            <span className="flex opacity-60 group-hover:opacity-100" onClick={e => e.stopPropagation()}>
              <button type="button" disabled={i === 0} title="Bring forward" onClick={() => s().moveVisualLayer(v.id, 'forward')} className="rounded p-0.5 text-slate-500 hover:bg-slate-200 disabled:opacity-30"><ChevronUp className="h-3.5 w-3.5" /></button>
              <button type="button" disabled={i === list.length - 1} title="Send backward" onClick={() => s().moveVisualLayer(v.id, 'backward')} className="rounded p-0.5 text-slate-500 hover:bg-slate-200 disabled:opacity-30"><ChevronDown className="h-3.5 w-3.5" /></button>
            </span>
            <button type="button" title={v.locked ? 'Unlock position and size' : 'Lock position and size'} aria-pressed={!v.locked} onClick={e => { e.stopPropagation(); s().updateVisual(v.id, x => ({ ...x, locked: !x.locked }), v.locked ? 'Unlock visual' : 'Lock visual'); }} className="rounded p-1 text-slate-500 hover:bg-slate-200">
              {v.locked ? <Lock className="h-3.5 w-3.5 text-amber-600" /> : <Unlock className="h-3.5 w-3.5" />}
            </button>
            <button type="button" title={v.hidden ? 'Show this visual' : 'Hide this visual'} aria-pressed={!v.hidden} onClick={e => { e.stopPropagation(); s().setVisualHidden(v.id, !v.hidden); }} className="rounded p-1 text-slate-500 hover:bg-slate-200">
              {v.hidden ? <EyeOff className="h-3.5 w-3.5" /> : <Eye className="h-3.5 w-3.5" />}
            </button>
          </div>
        ))}
      </div>
      <p className="border-t border-slate-200 px-3 py-2 text-[11px] text-slate-500">The top of the list is the top layer; the order is also the tab order. Click a name to rename it. Bookmarks remember which visuals are hidden.</p>
    </div>
  );
}

/** The Bookmarks pane: save the view of the page, then go back to it with a click or a button. */
export function BookmarksPane({ report, onClose }: { report: Report; onClose: () => void }) {
  const s = useStore.getState;
  const marks = report.bookmarks ?? [];
  const pageName = (id: string) => report.pages.find(p => p.id === id)?.name;
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <PaneHead title="Bookmarks" onClose={onClose} />
      <div className="border-b border-slate-200 px-3 py-2">
        <Btn size="sm" onClick={() => { const b = s().addBookmark(); if (b) s().toast(`Added "${b.name}": this page with its slicers, filters and hidden visuals.`, 'success'); }}><BookmarkPlus className="h-3.5 w-3.5" />Add</Btn>
      </div>
      <div className="min-h-0 flex-1 overflow-auto py-1">
        {!marks.length && <p className="px-3 py-2 text-xs text-slate-500">A bookmark saves the open page as it is now: the slicer selections, the filters on its visuals, the page and the whole report, the field each field parameter shows, and which visuals are hidden. Click a bookmark to go back to that view, or put it on a button.</p>}
        {marks.map(b => (
          <div key={b.id} className="group flex items-center gap-1 px-2 py-1 hover:bg-slate-50">
            <button type="button" onClick={() => s().applyBookmark(b.id)} className="flex min-w-0 flex-1 items-center gap-2 rounded px-1 py-0.5 text-left" title="Apply this bookmark">
              <BookmarkIcon className="h-3.5 w-3.5 shrink-0 text-slate-400" />
              <span className="min-w-0 flex-1">
                <span className="block truncate text-[13px] text-slate-800">{b.name}</span>
                <span className={cx('block truncate text-[11px]', pageName(b.pageId) ? 'text-slate-400' : 'text-amber-700')}>{pageName(b.pageId) ?? 'Its page was deleted'}</span>
              </span>
            </button>
            <Menu align="end" trigger={() => <span className="flex rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700"><MoreHorizontal className="h-3.5 w-3.5" /></span>} items={[
              { label: 'Update', icon: <RefreshCw className="h-4 w-4" />, onClick: () => { s().updateBookmark(b.id); s().toast(`"${b.name}" now saves this page as it is.`, 'success'); } },
              { label: 'Rename…', icon: <Pencil className="h-4 w-4" />, onClick: async () => { const n = await askText('Bookmark name', b.name); if (n?.trim()) s().renameBookmark(b.id, n); } },
              { divider: true },
              { label: 'Delete', icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: async () => { if (await askConfirm(`Delete bookmark "${b.name}"?`)) s().deleteBookmark(b.id); } },
            ]} />
          </div>
        ))}
      </div>
    </div>
  );
}

/** Bookmarks to pick from while presenting. */
export function bookmarkItems(report: Report): MenuItem[] {
  return (report.bookmarks ?? []).map(b => ({ label: b.name, icon: <BookmarkIcon className="h-4 w-4" />, onClick: () => useStore.getState().applyBookmark(b.id) }));
}
