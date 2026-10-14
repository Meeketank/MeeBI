// View > Custom Views and Review > Check accessibility, for sheets.

import { useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import { X, Eye, Trash2, Plus, Crosshair, Wand2, ImageIcon, Merge, FileSpreadsheet, Contrast, Table2, CheckCircle2, RefreshCw } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, TextInput, cx } from '../common';
import { askConfirm, askText } from '../ask';
import { captureView, saveView, deleteView, applyView, describeView } from '../../engine/customViews';
import { checkAccessibility, autoFix, setAltText, A11Y_LABEL, A11Y_WHY, type A11yIssue, type A11yKind } from '../../engine/accessibility';
import { colAxis, rowAxis } from './geometry';
import type { CustomView, Sheet } from '../../engine/types';

const reveal = () => requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:reveal')));

/** Excel's Custom Views: Show, Close, Add, Delete — here for every sheet of the workbook. */
export function CustomViewsDialog({ onClose }: { onClose: () => void }) {
  const sheets = useStore(s => s.wb.sheets);
  const activeId = useStore(s => s.activeSheetId);
  const all = useMemo(() => sheets.flatMap(sh => (sh.views ?? []).map(v => ({ sheet: sh, view: v }))), [sheets]);
  const [picked, setPicked] = useState<string | null>(all.find(x => x.sheet.id === activeId)?.view.id ?? all[0]?.view.id ?? null);
  const [name, setName] = useState('');
  const s = useStore.getState;
  const current = all.find(x => x.view.id === picked);

  const show = (sheet: Sheet, view: CustomView) => {
    s().setView('sheet');
    s().setActiveSheet(sheet.id);
    s().updateSheet(sheet.id, sh => applyView(sh, view), `Show view "${view.name}"`);
    useUi.getState().setZoom(view.zoom);
    s().select(sheet.id, view.selection.anchor, view.selection.focus);
    reveal();
    onClose();
  };
  const add = async () => {
    const n = name.trim();
    if (!n) { s().toast('Type a name for the view first.', 'error'); return; }
    const sheet = s().wb.sheets.find(x => x.id === s().activeSheetId)!;
    if ((sheet.views ?? []).some(v => v.name.toLowerCase() === n.toLowerCase()) && !(await askConfirm(`Replace the view "${n}"?`, 'A view with this name already exists on this sheet.'))) return;
    const sel = s().selections[sheet.id] ?? { anchor: { r: 0, c: 0 }, focus: { r: 0, c: 0 } };
    s().updateSheet(sheet.id, sh => saveView(sh, captureView(sh, n, useUi.getState().zoom, sel)), 'Add custom view');
    setName('');
    s().toast(`Saved the view "${n}". Show it any time from View > Custom views.`, 'success');
  };
  const remove = async () => {
    if (!current || !(await askConfirm(`Delete the view "${current.view.name}"?`, undefined, { danger: true, okLabel: 'Delete' }))) return;
    s().updateSheet(current.sheet.id, sh => deleteView(sh, current.view.id), 'Delete custom view');
    setPicked(null);
  };
  return (
    <Modal title="Custom views" onClose={onClose} width={520}
      footer={<>
        <Btn variant="ghost" className="mr-auto text-red-600" disabled={!current} onClick={remove}><Trash2 className="h-4 w-4" />Delete</Btn>
        <Btn onClick={onClose}>Close</Btn>
        <Btn variant="primary" disabled={!current} onClick={() => current && show(current.sheet, current.view)}><Eye className="h-4 w-4" />Show</Btn>
      </>}>
      <p className="mb-3 text-xs text-slate-500">A view remembers the hidden rows and columns, the filter, the zoom and the selected cells of a sheet. Showing it puts them back. Undo (Ctrl+Z) goes back to how it was.</p>
      <div role="listbox" aria-label="Views" className="mb-3 max-h-64 overflow-auto rounded-md border border-slate-200">
        {!all.length && <div className="p-3 text-sm text-slate-400">No views yet. Set the sheet up the way you want to see it, then add a view below.</div>}
        {all.map(({ sheet, view }) => (
          <button type="button" role="option" aria-selected={view.id === picked} key={view.id} onClick={() => setPicked(view.id)} onDoubleClick={() => show(sheet, view)}
            className={cx('flex w-full flex-col items-start border-b border-slate-100 px-3 py-2 text-left last:border-b-0', view.id === picked ? 'bg-blue-50' : 'hover:bg-slate-50')}>
            <span className="text-sm font-medium text-slate-800">{view.name} <span className="font-normal text-slate-400">· {sheet.name}</span></span>
            <span className="text-[11px] text-slate-500">{describeView(view)}</span>
          </button>
        ))}
      </div>
      <div className="flex gap-2">
        <TextInput placeholder="Name for a view of this sheet as it is now" value={name} onChange={e => setName(e.target.value)} onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') void add(); }} aria-label="View name" />
        <Btn onClick={add}><Plus className="h-4 w-4" />Add</Btn>
      </div>
    </Modal>
  );
}

const KIND_ICON: Record<A11yKind, JSX.Element> = {
  altText: <ImageIcon className="h-3.5 w-3.5" />, mergedCells: <Merge className="h-3.5 w-3.5" />, sheetName: <FileSpreadsheet className="h-3.5 w-3.5" />,
  contrast: <Contrast className="h-3.5 w-3.5" />, tableHeader: <Table2 className="h-3.5 w-3.5" />,
};
const KIND_ORDER: A11yKind[] = ['altText', 'tableHeader', 'mergedCells', 'contrast', 'sheetName'];

/** The cell under a chart's or picture's top-left corner. */
function cellAt(sheet: Sheet, x: number, y: number) {
  return { r: rowAxis(sheet, new Set()).indexAt(y), c: colAxis(sheet).indexAt(x) };
}

/** Review > Check accessibility: a pane that stays open beside the sheet while issues are fixed. */
export function AccessibilityPane({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const issues = useMemo(() => checkAccessibility(wb), [wb]);
  const [open, setOpen] = useState<string | null>(null);
  const s = useStore.getState;
  const groups = KIND_ORDER.map(k => ({ kind: k, items: issues.filter(i => i.kind === k) })).filter(g => g.items.length);

  const goTo = (i: A11yIssue) => {
    s().setView('sheet');
    s().setActiveSheet(i.sheetId);
    const sheet = s().wb.sheets.find(x => x.id === i.sheetId);
    if (!sheet) return;
    if (i.range) s().select(i.sheetId, { r: i.range.r1, c: i.range.c1 }, { r: i.range.r2, c: i.range.c2 });
    else if (i.chartId || i.objectId) {
      const o = i.chartId ? sheet.charts?.find(c => c.id === i.chartId) : sheet.objects?.find(c => c.id === i.objectId);
      if (o) { const a = cellAt(sheet, o.x, o.y); s().select(i.sheetId, a); }
    }
    reveal();
  };
  const fix = async (i: A11yIssue) => {
    if (i.kind === 'altText') {
      goTo(i);
      const text = await askText(`Alternative text for ${i.where}`, i.suggestion ?? '', 'Describe what the chart or picture shows in a sentence or two, for people using a screen reader.');
      if (text?.trim()) s().commit('Alt text', w => setAltText(w, i.sheetId, { chartId: i.chartId, objectId: i.objectId }, text));
      return;
    }
    if (i.kind === 'sheetName') {
      const name = await askText(`New name for ${i.sheetName}`, i.suggestion || i.sheetName, 'A short name that says what is on the sheet.');
      if (name?.trim() && name.trim() !== i.sheetName) s().renameSheet(i.sheetId, name.trim());
      return;
    }
    const label = i.kind === 'mergedCells' ? 'Unmerge cells' : i.kind === 'contrast' ? 'Readable text colour' : 'Name table headers';
    s().commit(label, w => autoFix(w, i) ?? w);
    s().toast(`${label}: done. Press Ctrl+Z to undo.`, 'success');
  };
  const fixLabel = (i: A11yIssue) => (i.kind === 'altText' ? 'Add alt text' : i.kind === 'sheetName' ? 'Rename' : i.kind === 'mergedCells' ? 'Unmerge' : i.kind === 'contrast' ? `Use ${i.suggestion === '#ffffff' ? 'white' : 'black'} text` : 'Name blank headers');
  const canFix = (i: A11yIssue) => i.autoFix || i.kind === 'altText' || i.kind === 'sheetName';
  const fixAll = () => {
    const simple = issues.filter(i => i.autoFix);
    s().commit('Fix accessibility issues', w => simple.reduce((acc, i) => autoFix(acc, i) ?? acc, w));
    s().toast(`Fixed ${simple.length} issue${simple.length === 1 ? '' : 's'}. Press Ctrl+Z to undo.`, 'success');
  };

  return createPortal(
    <aside role="complementary" aria-label="Accessibility" className="anim-fade fixed bottom-3 right-3 top-28 z-[800] flex w-[340px] max-w-[calc(100vw-24px)] flex-col rounded-xl border border-slate-200 bg-white shadow-2xl">
      <div className="flex items-center gap-2 border-b border-slate-200 px-4 py-2.5">
        <h2 className="flex-1 text-sm font-semibold text-slate-900">Accessibility</h2>
        <button type="button" className="rounded p-1 text-slate-400 hover:bg-slate-100" onClick={onClose} aria-label="Close"><X className="h-4 w-4" /></button>
      </div>
      <div className="flex items-center gap-2 border-b border-slate-100 px-4 py-2 text-xs text-slate-600">
        <span className="flex-1">{issues.length ? `${issues.length} issue${issues.length === 1 ? '' : 's'}: ${issues.filter(i => i.severity === 'error').length} error${issues.filter(i => i.severity === 'error').length === 1 ? '' : 's'}, ${issues.filter(i => i.severity === 'warning').length} warning${issues.filter(i => i.severity === 'warning').length === 1 ? '' : 's'}` : 'No issues found'}</span>
        {issues.some(i => i.autoFix) && <Btn size="sm" onClick={fixAll} title="Unmerge cells, make text readable and name blank table headers"><Wand2 className="h-3.5 w-3.5" />Fix simple ones</Btn>}
      </div>
      <div className="min-h-0 flex-1 overflow-auto">
        {!issues.length && (
          <div className="flex flex-col items-center gap-2 p-6 text-center text-sm text-slate-600">
            <CheckCircle2 className="h-8 w-8 text-emerald-600" />
            People with disabilities should not have trouble reading this workbook.
          </div>
        )}
        {groups.map(g => (
          <section key={g.kind} className="border-b border-slate-100 px-4 py-2">
            <h3 className="mb-1 flex items-center gap-1.5 text-xs font-semibold text-slate-700">
              <span className={cx(g.items[0].severity === 'error' ? 'text-red-600' : g.items[0].severity === 'warning' ? 'text-amber-600' : 'text-blue-600')}>{KIND_ICON[g.kind]}</span>
              {A11Y_LABEL[g.kind]} ({g.items.length})
            </h3>
            <p className="mb-1.5 text-[11px] leading-snug text-slate-500">{A11Y_WHY[g.kind]}</p>
            {g.items.slice(0, 100).map(i => (
              <div key={i.id} className="mb-1 rounded border border-slate-200 text-xs">
                <button type="button" className="flex w-full items-center gap-1 px-2 py-1.5 text-left hover:bg-slate-50" onClick={() => { setOpen(o => (o === i.id ? null : i.id)); goTo(i); }} aria-expanded={open === i.id}>
                  <span className="flex-1 truncate"><span className="font-medium text-slate-800">{i.where}</span><span className="text-slate-400"> · {i.sheetName}</span></span>
                </button>
                {open === i.id && (
                  <div className="border-t border-slate-100 px-2 py-1.5">
                    <p className="mb-1.5 text-slate-600">{i.message}</p>
                    <div className="flex gap-1.5">
                      <Btn size="sm" onClick={() => goTo(i)}><Crosshair className="h-3.5 w-3.5" />Go to</Btn>
                      {canFix(i) && <Btn size="sm" variant="primary" onClick={() => void fix(i)}>{fixLabel(i)}</Btn>}
                    </div>
                  </div>
                )}
              </div>
            ))}
            {g.items.length > 100 && <p className="text-[11px] text-slate-400">and {g.items.length - 100} more</p>}
          </section>
        ))}
      </div>
      <div className="flex items-center gap-1 border-t border-slate-100 px-4 py-2 text-[11px] text-slate-400"><RefreshCw className="h-3 w-3" />Updates as you edit.</div>
    </aside>,
    document.body,
  );
}
