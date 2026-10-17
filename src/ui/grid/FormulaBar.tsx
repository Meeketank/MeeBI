import { useEffect, useMemo, useState, useSyncExternalStore } from 'react';
import { FunctionSquare, X, Check, Lightbulb, Wrench, ChevronDown, ChevronUp, AlignLeft, Minus, BookOpen } from 'lucide-react';
import { prettyFormula, compactFormula } from '../../engine/formula/pretty';
import { useStore, isLocked } from '../../store/store';
import { useUi } from '../../store/ui';
import { useEdit, editTextFor } from './edit';
import { EditorInput } from './EditorInput';
import { parseRange, rangeToA1, colToLetters, normRange } from '../../engine/address';
import { fixFormula, type FormulaFix } from '../../engine/formula/intent';
import { getRaw, getStyle } from '../../engine/workbook';
import { isFormula } from '../../engine/formula/parser';
import type { Sheet } from '../../engine/types';
import { formulaEnglish } from '../../engine/explainEnglish';
import { bigBridge, bigActiveNow, subscribeBigActive } from '../../store/bigBridge';
import { findAll } from '../../engine/findReplace';
import { nextFrame } from '../shell/Loading';

const MEANING_KEY = 'meebi.formulaMeaning';
const readMeaning = () => { try { return localStorage.getItem(MEANING_KEY) === '1'; } catch { return false; } };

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
  // Format Cells → Protection → Hidden: on a protected sheet the formula stays out of sight
  const hidden = isLocked(sheet, anchor.r, anchor.c) && !!getStyle(sheet, anchor.r, anchor.c)?.hideFx;
  // a big table's rows are in DuckDB, not in the sheet: its grid says what the active cell holds
  const bigNow = useSyncExternalStore(subscribeBigActive, bigActiveNow);
  const bigCell = bigNow && bigNow.sheetId === sheet.id ? bigNow : null;
  const text = bigCell ? bigCell.text : hidden ? '' : editTextFor(sheet, anchor.r, anchor.c, engine.getValue(sheet.id, anchor.r, anchor.c));
  // a cell filled by a dynamic array shows the formula it came from, greyed out (it can't be edited there)
  const spill = !text && !hidden && !bigCell ? engine.spillRangeAt(sheet.id, anchor.r, anchor.c) : null;
  const ghost = spill && (spill.r1 !== anchor.r || spill.c1 !== anchor.c) ? String(getRaw(sheet, spill.r1, spill.c1) ?? '') : '';

  const jump = async () => {
    const s = useStore.getState();
    const v = nameBox.trim();
    if (!v) return;
    const t = tables.find(x => x.name.toLowerCase() === v.toLowerCase());
    if (t) {
      if (t.sheetId !== s.activeSheetId) s.setActiveSheet(t.sheetId);
      s.select(t.sheetId, { r: t.headerRow, c: t.c1 }, { r: t.endRow, c: t.c2 });
      focusGridSoon();
      window.dispatchEvent(new Event('meebi:reveal'));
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
    if (rg) {
      const maxR = Math.max(rg.r1, rg.r2);
      const maxC = Math.max(rg.c1, rg.c2);
      const isHeavy = maxR > 2000 || maxC > 100;
      if (isHeavy) {
        useUi.getState().setLoading({
          title: `Navigating to ${v.toUpperCase()}`,
          done: 0.3,
          stage: `Expanding grid capacity to row ${maxR + 1}, column ${colToLetters(maxC)}…`,
          note: 'Allocating cells dynamically and centering viewport without row caps.',
        });
        await nextFrame();
      }
      s.growSheet(sid, maxR + 100, maxC + 40);
      s.select(sid, { r: rg.r1, c: rg.c1 }, { r: rg.r2, c: rg.c2 });
      if (isHeavy) {
        useUi.getState().setLoading({
          title: `Navigating to ${v.toUpperCase()}`,
          done: 0.85,
          stage: 'Centering viewport on destination cell…',
        });
        await nextFrame();
      }
      focusGridSoon();
      window.dispatchEvent(new Event('meebi:reveal'));
      if (isHeavy) {
        setTimeout(() => {
          useUi.getState().setLoading(null);
          window.dispatchEvent(new Event('meebi:reveal'));
        }, 100);
      }
      return;
    }

    const isHeavySearch = v.length >= 6;
    if (isHeavySearch) {
      useUi.getState().setLoading({
        title: `Searching for "${v}"`,
        done: 0.3,
        stage: 'Scanning large datasets and workbook records…',
        note: 'Searching across full sheet cells, big tables, and DuckDB columnar memory.',
      });
      await nextFrame();
    }
    try {
      // Smart search & Go-To for values/IDs (e.g. searching Order ID, customer code, or text)
      const bb = bigBridge(sid);
      if (bb?.findAndGo) {
        const found = await bb.findAndGo(v);
        if (found) {
          setNameBox(label);
          focusGridSoon();
          window.dispatchEvent(new Event('meebi:reveal'));
          return;
        }
      }

      // Search active sheet cells
      const hits = findAll(s.wb, v, { matchCase: false, whole: false, regex: false, scope: 'sheet', lookIn: 'values', sheetId: sid, selection: { r1: 0, c1: 0, r2: 0, c2: 0 } }, (id, r, c) => s.engine.getValue(id, r, c));
      if (Array.isArray(hits) && hits.length > 0) {
        const hit = hits[0];
        s.select(hit.sheetId, { r: hit.r, c: hit.c });
        window.dispatchEvent(new Event('meebi:reveal'));
        s.toast(`Found "${v}" at ${colToLetters(hit.c)}${hit.r + 1}.`, 'success');
        setNameBox(label);
        focusGridSoon();
        return;
      }

      // Search across the workbook
      const allHits = findAll(s.wb, v, { matchCase: false, whole: false, regex: false, scope: 'workbook', lookIn: 'values', sheetId: sid, selection: { r1: 0, c1: 0, r2: 0, c2: 0 } }, (id, r, c) => s.engine.getValue(id, r, c));
      if (Array.isArray(allHits) && allHits.length > 0) {
        const hit = allHits[0];
        if (s.activeSheetId !== hit.sheetId) s.setActiveSheet(hit.sheetId);
        s.select(hit.sheetId, { r: hit.r, c: hit.c });
        window.dispatchEvent(new Event('meebi:reveal'));
        s.toast(`Found "${v}" in ${hit.sheetName} at ${colToLetters(hit.c)}${hit.r + 1}.`, 'success');
        setNameBox(label);
        focusGridSoon();
        return;
      }

      s.toast(`No match found for "${v}" across cells, tables, or records.`, 'info');
      setNameBox(label);
    } finally {
      if (isHeavySearch) useUi.getState().setLoading(null);
    }
  };

  const expanded = useUi(u => u.barExpanded);
  const shown = edit.active ? edit.text : text;
  const isF = shown.startsWith('=') && shown.length > 1;
  // what the formula does, in plain English: a tooltip on the book button, and a strip when it is switched on
  const meaning = useMemo(() => (isF && !hidden && !edit.active ? formulaEnglish(shown) : null), [isF, hidden, edit.active, shown]);
  const [showMeaning, setShowMeaning] = useState(readMeaning);
  const toggleMeaning = () => { const next = !showMeaning; setShowMeaning(next); try { localStorage.setItem(MEANING_KEY, next ? '1' : '0'); } catch { /* the choice lasts this session only */ } };
  /** rewrite the formula's layout (indented lines, or one line); the calculation doesn't change */
  const relayout = (fn: (t: string) => string) => {
    const next = fn(shown);
    if (next === shown) return;
    if (edit.active) { edit.setText(next, next.length); return; }
    const err = useStore.getState().setCellInput(sheet.id, anchor.r, anchor.c, next);
    if (err) useStore.getState().toast(err, 'error');
  };

  const startBarEdit = () => {
    const bb = bigBridge(sheet.id);
    if (bb) { bb.editActive(); return; }
    if (useEdit.getState().active) { useEdit.setState({ origin: 'bar' }); return; }
    edit.start(sheet.id, anchor.r, anchor.c, text, 'edit', 'bar');
  };

  return (
    <>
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
      <EditorInput variant="bar" readOnlyText={text || ghost} onFocusBar={startBarEdit} highlight={!ghost || edit.active} expanded={expanded}
        className={`block min-h-7 w-full px-2 py-1 font-mono text-[13px] leading-5 ${ghost && !edit.active ? 'text-slate-400' : 'text-slate-800'}`} />
      <div className="flex h-7 shrink-0 items-center text-slate-500">
        {meaning && <button type="button" className={`rounded p-1 hover:bg-slate-100 hover:text-blue-600 ${showMeaning ? 'text-blue-600' : ''}`} title={`In plain English: ${meaning}\n\nClick to ${showMeaning ? 'hide' : 'keep'} this under the formula bar.`} aria-pressed={showMeaning} onMouseDown={e => e.preventDefault()} onClick={toggleMeaning}><BookOpen className="h-4 w-4" /></button>}
        {isF && !hidden && <button type="button" className="hidden rounded p-1 hover:bg-slate-100 hover:text-blue-600 sm:block" title="Lay the formula out over indented lines" onMouseDown={e => e.preventDefault()} onClick={() => { relayout(t => prettyFormula(t)); useUi.getState().setBarExpanded(true); }}><AlignLeft className="h-4 w-4" /></button>}
        {isF && !hidden && /\n/.test(shown) && <button type="button" className="hidden rounded p-1 hover:bg-slate-100 hover:text-blue-600 sm:block" title="Put the formula back on one line" onMouseDown={e => e.preventDefault()} onClick={() => relayout(compactFormula)}><Minus className="h-4 w-4" /></button>}
        <button type="button" className="rounded p-1 hover:bg-slate-100 hover:text-blue-600" title={expanded ? 'Collapse the formula bar (Ctrl+Shift+U)' : 'Expand the formula bar (Ctrl+Shift+U)'} aria-expanded={expanded}
          onMouseDown={e => e.preventDefault()} onClick={() => useUi.getState().setBarExpanded(!expanded)}>{expanded ? <ChevronUp className="h-4 w-4" /> : <ChevronDown className="h-4 w-4" />}</button>
      </div>
    </div>
    {meaning && showMeaning && (
      <div className="flex items-start gap-2 border-b border-slate-200 bg-slate-50 px-3 py-1 text-[12px] text-slate-700" role="note" aria-label="Formula in plain English">
        <BookOpen className="mt-0.5 h-3.5 w-3.5 shrink-0 text-blue-600" /><span>{meaning}</span>
      </div>
    )}
    <FormulaAssist sheet={sheet} r={anchor.r} c={anchor.c} />
    </>
  );
}

/**
 * "Use this instead" strip under the formula bar: corrected formulas for a
 * formula that fails or returns an error, and tips for clumsy ones.
 */
function FormulaAssist({ sheet, r, c }: { sheet: Sheet; r: number; c: number }) {
  const edit = useEdit();
  const engine = useStore(s => s.engine);
  const gen = useStore(s => s.gen);
  const [dismissed, setDismissed] = useState<string | null>(null);
  const [showTips, setShowTips] = useState(false);
  const raw = getRaw(sheet, r, c);
  const editing = edit.active && !!edit.error && edit.text.startsWith('=');
  const formula = editing ? edit.text : isFormula(raw) ? (raw as string) : '';
  const fixes: FormulaFix[] = useMemo(() => {
    if (!formula) return [];
    return editing ? fixFormula(formula, undefined, edit.error) : fixFormula(formula, engine.getValue(sheet.id, r, c));
  }, [formula, editing, edit.error, engine, sheet.id, r, c, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { setShowTips(false); }, [formula]);
  if (!fixes.length || dismissed === formula + r + ':' + c) return null;
  const isFix = fixes.some(f => f.kind === 'fix');
  if (!isFix && !showTips) {
    return (
      <div className="flex items-center gap-2 border-b border-slate-200 bg-sky-50/60 px-3 py-0.5 text-[11px] text-sky-800">
        <Lightbulb className="h-3 w-3 shrink-0" />
        <button type="button" className="truncate hover:underline" onClick={() => setShowTips(true)}>Tip: {fixes[0].title}</button>
        <button type="button" aria-label="Hide tip" className="ml-auto rounded p-0.5 hover:bg-sky-100" onClick={() => setDismissed(formula + r + ':' + c)}><X className="h-3 w-3" /></button>
      </div>
    );
  }
  const apply = (f: FormulaFix) => {
    if (!f.formula) return;
    const needsArgs = /\(\)$/.test(f.formula) && !/^=(TODAY|NOW|RAND|PI|NA)\(\)$/i.test(f.formula);
    if (editing || needsArgs) {
      const ed = useEdit.getState();
      if (!ed.active) ed.start(sheet.id, r, c, f.formula, 'edit', 'bar');
      useEdit.getState().setText(f.formula, needsArgs ? f.formula.length - 1 : f.formula.length);
      if (!needsArgs) useEdit.getState().commit('none');
      return;
    }
    const err = useStore.getState().setCellInput(sheet.id, r, c, f.formula);
    if (err) useStore.getState().toast(err, 'error');
    else useStore.getState().toast(`Formula updated to ${f.formula}`, 'success');
    focusGridSoon();
  };
  return (
    <div className={isFix ? 'border-b border-amber-200 bg-amber-50 px-3 py-1.5' : 'border-b border-sky-200 bg-sky-50 px-3 py-1.5'} role="region" aria-label="Formula suggestions">
      <div className={`mb-1 flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide ${isFix ? 'text-amber-800' : 'text-sky-800'}`}>
        {isFix ? <Wrench className="h-3 w-3" /> : <Lightbulb className="h-3 w-3" />}
        {isFix ? 'Fix this formula' : 'A better way'}
        <button type="button" aria-label="Hide suggestions" className="ml-auto rounded p-0.5 hover:bg-black/5" onMouseDown={e => e.preventDefault()} onClick={() => setDismissed(formula + r + ':' + c)}><X className="h-3 w-3" /></button>
      </div>
      <div className="flex flex-wrap gap-1.5">
        {fixes.map((f, i) => (
          <div key={i} className="flex min-w-0 max-w-full items-center gap-2 rounded-md border border-slate-200 bg-white px-2 py-1 text-xs shadow-sm">
            <div className="min-w-0">
              <div className="font-medium text-slate-800">{f.title}</div>
              <div className="truncate text-[11px] text-slate-500" title={f.detail}>{f.detail}</div>
              {f.formula && <code className="block truncate font-mono text-[11px] text-blue-700" title={f.formula}>{f.formula}</code>}
            </div>
            {f.formula && <button type="button" className="shrink-0 rounded bg-blue-600 px-2 py-1 text-[11px] font-medium text-white hover:bg-blue-700" onMouseDown={e => e.preventDefault()} onClick={() => apply(f)}>Use this</button>}
          </div>
        ))}
      </div>
    </div>
  );
}
