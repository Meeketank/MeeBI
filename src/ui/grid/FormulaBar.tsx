import { useEffect, useState } from 'react';
import { FunctionSquare, X, Check } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { useEdit, editTextFor } from './edit';
import { EditorInput } from './EditorInput';
import { parseRange, rangeToA1, colToLetters, normRange } from '../../engine/address';

export const focusGridSoon = () => {
  // focus now so the very next keystroke reaches the grid, and again after React re-renders
  window.dispatchEvent(new Event('meebi:focus-grid'));
  requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:focus-grid')));
};

export function FormulaBar() {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
  const sel = useStore(s => s.selections[s.activeSheetId]);
  const gen = useStore(s => s.gen);
  const engine = useStore(s => s.engine);
  const tables = useStore(s => s.wb.tables);
  const edit = useEdit();
  const anchor = sel?.anchor ?? { r: 0, c: 0 };
  const range = normRange({ r1: anchor.r, c1: anchor.c, r2: sel?.focus.r ?? 0, c2: sel?.focus.c ?? 0 });
  const full = range.r1 === 0 && range.r2 >= sheet.rowCount - 1;
  const fullR = range.c1 === 0 && range.c2 >= sheet.colCount - 1;
  const label = full && fullR ? 'All' : full ? `${colToLetters(range.c1)}:${colToLetters(range.c2)}` : fullR ? `${range.r1 + 1}:${range.r2 + 1}` : rangeToA1(range);
  const [nameBox, setNameBox] = useState(label);
  useEffect(() => setNameBox(label), [label]);
  void gen;
  const text = editTextFor(sheet, anchor.r, anchor.c, engine.getValue(sheet.id, anchor.r, anchor.c));

  const jump = () => {
    const s = useStore.getState();
    const v = nameBox.trim();
    const t = tables.find(x => x.name.toLowerCase() === v.toLowerCase());
    if (t) {
      if (t.sheetId !== s.activeSheetId) s.setActiveSheet(t.sheetId);
      s.select(t.sheetId, { r: t.headerRow, c: t.c1 }, { r: t.endRow, c: t.c2 });
      focusGridSoon();
      return;
    }
    const bang = v.lastIndexOf('!');
    let sid = sheet.id;
    if (bang > 0) {
      const name = v.slice(0, bang).replace(/^'|'$/g, '');
      const sh = s.wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase());
      if (!sh) { s.toast(`No sheet named ${name}`, 'error'); return; }
      sid = sh.id;
      s.setActiveSheet(sid);
    }
    const rg = parseRange(bang > 0 ? v.slice(bang + 1) : v);
    if (!rg) { s.toast(`"${v}" isn't a valid reference or table name.`, 'error'); setNameBox(label); return; }
    const r2 = Math.min(rg.r2, sheet.rowCount - 1), c2 = Math.min(rg.c2, sheet.colCount - 1);
    s.growSheet(sid, rg.r1 + 50, rg.c1 + 5);
    s.select(sid, { r: rg.r1, c: rg.c1 }, { r: Math.max(rg.r1, r2), c: Math.max(rg.c1, c2) });
    focusGridSoon();
  };

  const startBarEdit = () => {
    if (useEdit.getState().active) { useEdit.setState({ origin: 'bar' }); return; }
    edit.start(sheet.id, anchor.r, anchor.c, text, 'edit', 'bar');
  };

  return (
    <div className="flex items-start gap-1 border-b border-slate-200 bg-white px-2 py-1">
      <input
        aria-label="Name box"
        className="h-7 w-20 shrink-0 rounded border border-slate-300 px-2 text-xs font-medium sm:w-28 text-slate-700 focus:border-blue-500 focus:outline-none"
        value={nameBox}
        onChange={e => setNameBox(e.target.value)}
        onFocus={e => e.target.select()}
        onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') { jump(); (e.target as HTMLInputElement).blur(); } if (e.key === 'Escape') { setNameBox(label); (e.target as HTMLInputElement).blur(); focusGridSoon(); } }}
        title="Type a cell, range (B2:D10) or table name and press Enter"
      />
      <div className="flex h-7 items-center gap-0.5 border-r border-slate-200 pr-1 text-slate-500">
        {edit.active ? (
          <>
            <button type="button" className="rounded p-1 hover:bg-slate-100 hover:text-red-600" title="Cancel (Esc)" onMouseDown={e => { e.preventDefault(); edit.cancel(); }}><X className="h-4 w-4" /></button>
            <button type="button" className="rounded p-1 hover:bg-slate-100 hover:text-green-600" title="Enter" onMouseDown={e => { e.preventDefault(); edit.commit('none'); }}><Check className="h-4 w-4" /></button>
          </>
        ) : <span className="hidden w-[52px] sm:block" />}
        <button type="button" className="rounded p-1 hover:bg-slate-100 hover:text-blue-600" title="Insert function" onClick={() => useUi.getState().open('insertFunction')}><FunctionSquare className="h-4 w-4" /></button>
      </div>
      <EditorInput variant="bar" readOnlyText={text} onFocusBar={startBarEdit}
        className="block min-h-7 w-full px-2 py-1 font-mono text-[13px] leading-5 text-slate-800"
        style={{ maxHeight: 120 }} />
    </div>
  );
}
