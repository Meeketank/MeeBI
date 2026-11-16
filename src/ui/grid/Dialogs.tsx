import { useEffect, useMemo, useRef, useState } from 'react';
import { bigBridge } from '../../store/bigBridge';
import { ArrowDown, ArrowUp, Pencil, Plus, Trash2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, TextInput, Select, Field, Checkbox, cx } from '../common';
import { isDateFormat } from '../../engine/format';
import { currentRegion, getRaw } from '../../engine/workbook';
import { parseRange, rangeToA1, colToLetters, normRange } from '../../engine/address';
import { FUNCTION_HELP, FUNCTION_CATEGORIES } from '../../engine/formula/help';
import { allFunctionNames } from '../../engine/formula/functions';
import { suggestFunctions } from '../../engine/formula/intent';
import { COND_LABEL } from '../../engine/model';
import { HIGHLIGHT_STYLES, SCALE_PRESETS, cfDescription } from './condFormat';
import { bigFormulaSupported } from '../data/bigCondFormat';
import { useEdit } from './edit';
import { FormatCellsDialog } from './FormatCells';
import { FindReplaceDialog, PasteSpecialDialog, UnhideSheetsDialog, CommentsDialog, InsertCellsDialog } from './GridTools';
import type { CellStyle, CondFormat, CondOp, Range } from '../../engine/types';
import { isError } from '../../engine/types';
import { isFormula, parse } from '../../engine/formula/parser';
import { goalSeekAndKeep } from '../finance/actions';
import { ShortcutsSheet } from '../shell/ShortcutsSheet';

export function GridDialogs() {
  const dialog = useUi(s => s.dialog);
  if (!dialog) return null;
  const close = () => useUi.getState().close();
  switch (dialog.kind) {
    case 'formatCells': return <FormatCellsDialog onClose={close} initialTab={(dialog.payload as { tab?: 'Number' } | undefined)?.tab} />;
    case 'find': case 'replace': {
      // a big table finds and replaces in every row, from its own bar
      const bb = bigBridge(useStore.getState().activeSheetId);
      if (bb) { queueMicrotask(() => { close(); bb.openFind(dialog.kind === 'replace'); }); return null; }
      return <FindReplaceDialog replace={dialog.kind === 'replace'} onClose={close} />;
    }
    case 'pasteSpecial': return <PasteSpecialDialog onClose={close} />;
    case 'unhideSheets': return <UnhideSheetsDialog onClose={close} />;
    case 'insertCells': return <InsertCellsDialog onClose={close} insert={!!(dialog.payload as { insert?: boolean } | undefined)?.insert} />;
    case 'comments': return <CommentsDialog onClose={close} />;
    case 'sort': return <SortDialog onClose={close} payload={dialog.payload as { asc?: boolean; quick?: boolean } | undefined} />;
    case 'condFormat': { const p = dialog.payload as { op?: CondOp; kind?: 'formula'; edit?: string; back?: boolean } | undefined; return <CondFormatDialog onClose={p?.back ? () => useUi.getState().open('manageRules') : close} initialOp={p?.op} initialKind={p?.kind} editId={p?.edit} />; }
    case 'manageRules': return <ManageRulesDialog onClose={close} />;
    case 'insertFunction': return <InsertFunctionDialog onClose={close} />;
    case 'goalSeek': return <GoalSeekDialog onClose={close} />;
    case 'removeDuplicates': return <RemoveDuplicatesDialog onClose={close} />;
    case 'textToColumns': return <TextToColumnsDialog onClose={close} />;
    case 'createTable': return <CreateTableDialog onClose={close} />;
    case 'goTo': return <GoToDialog onClose={close} />;
    case 'shortcuts': return <ShortcutsSheet onClose={close} />;
    default: return null;
  }
}

function useActive() {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
  const range = useStore.getState().selectedRange(sheet.id);
  return { sheet, range };
}

/** Selection, or the surrounding table / data region when a single cell is selected. */
function dataRegion(): { range: Range; hasHeader: boolean } {
  const s = useStore.getState();
  const sheet = s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  const rg = s.selectedRange();
  const t = s.wb.tables.find(t => t.sheetId === sheet.id && rg.r1 >= t.headerRow && rg.r1 <= t.endRow && rg.c1 >= t.c1 && rg.c1 <= t.c2);
  if (t && rg.r1 === rg.r2) return { range: { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, hasHeader: true };
  const region = rg.r1 === rg.r2 && rg.c1 === rg.c2 ? currentRegion(sheet, rg.r1, rg.c1) : { ...rg, r2: Math.min(rg.r2, Math.max(rg.r1, sheet.rows.length - 1)) };
  const first = getRaw(sheet, region.r1, region.c1), second = getRaw(sheet, region.r1 + 1, region.c1);
  const hasHeader = typeof first === 'string' && !isFormula(first) && (typeof second !== 'string' || region.r2 - region.r1 > 0 && [...Array(region.c2 - region.c1 + 1)].some((_, i) => typeof getRaw(sheet, region.r1, region.c1 + i) === 'string' && typeof getRaw(sheet, region.r1 + 1, region.c1 + i) === 'number'));
  return { range: region, hasHeader };
}

// ── Sort ─────────────────────────────────────────────────────────────────

function SortDialog({ onClose, payload }: { onClose: () => void; payload?: { asc?: boolean; quick?: boolean } }) {
  const { sheet, range: sel } = useActive();
  const init = useMemo(() => dataRegion(), []);
  const [hasHeader, setHasHeader] = useState(init.hasHeader);
  const [keys, setKeys] = useState<{ col: number; asc: boolean }[]>([{ col: Math.max(init.range.c1, Math.min(sel.c1, init.range.c2)), asc: payload?.asc ?? true }]);
  const colName = (c: number) => (hasHeader ? `${String(getRaw(sheet, init.range.r1, c) ?? '')} (${colToLetters(c)})` : `Column ${colToLetters(c)}`);
  const run = (k = keys) => { useStore.getState().sort(init.range, k, hasHeader); onClose(); };
  // the ribbon's A-Z / Z-A buttons sort at once; once only, even when React renders twice (one undo step)
  const ran = useRef(false);
  useEffect(() => { if (payload?.quick && !ran.current) { ran.current = true; run(); } });
  if (payload?.quick) return null;
  const colsOpts = Array.from({ length: init.range.c2 - init.range.c1 + 1 }, (_, i) => ({ value: String(init.range.c1 + i), label: colName(init.range.c1 + i) }));
  return (
    <Modal title="Sort" onClose={onClose} width={520} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={() => run()}>Sort</Btn></>}>
      <p className="mb-3 text-sm text-slate-600">Sorting <b className="font-mono">{rangeToA1(init.range)}</b>. Rows move together, including their formatting.</p>
      <Checkbox checked={hasHeader} onChange={setHasHeader} label="My data has headers" />
      <div className="mt-3 space-y-2">
        {keys.map((k, i) => (
          <div key={i} className="flex items-center gap-2">
            <span className="w-16 text-xs text-slate-500">{i === 0 ? 'Sort by' : 'Then by'}</span>
            <Select value={String(k.col)} onChange={v => setKeys(ks => ks.map((x, j) => (j === i ? { ...x, col: +v } : x)))} options={colsOpts} />
            <Select className="w-36" value={k.asc ? 'asc' : 'desc'} onChange={v => setKeys(ks => ks.map((x, j) => (j === i ? { ...x, asc: v === 'asc' } : x)))} options={[{ value: 'asc', label: 'A to Z, smallest first' }, { value: 'desc', label: 'Z to A, largest first' }]} />
            {keys.length > 1 && <button type="button" className="rounded p-1 text-slate-400 hover:text-red-600" onClick={() => setKeys(ks => ks.filter((_, j) => j !== i))}><Trash2 className="h-4 w-4" /></button>}
          </div>
        ))}
      </div>
      <Btn size="sm" variant="ghost" className="mt-2" onClick={() => setKeys(ks => [...ks, { col: init.range.c1, asc: true }])}><Plus className="h-3.5 w-3.5" />Add level</Btn>
    </Modal>
  );
}

// ── Conditional formatting ───────────────────────────────────────────────

const RULE_OPS: CondOp[] = ['gt', 'gte', 'lt', 'lte', 'between', 'eq', 'neq', 'contains', 'notContains', 'begins', 'ends', 'blank', 'notBlank', 'duplicate', 'unique', 'top10', 'aboveAvg', 'belowAvg'];

type RuleKind = 'rule' | 'formula' | 'scale' | 'bar';

const sameStyle = (a: CellStyle, b: CellStyle) => JSON.stringify(a) === JSON.stringify(b);

function CondFormatDialog({ onClose, initialOp, initialKind, editId }: { onClose: () => void; initialOp?: CondOp; initialKind?: 'formula'; editId?: string }) {
  const { sheet, range } = useActive();
  // editing a rule from Manage rules: start from what it has
  const editing = editId ? sheet.condFormats.find(x => x.id === editId) : undefined;
  const [kind, setKind] = useState<RuleKind>(editing && editing.kind !== 'icons' ? editing.kind : initialKind ?? 'rule');
  const [rangeText, setRangeText] = useState(editing ? rangeToA1(editing.range) : rangeToA1({ ...range, r2: Math.min(range.r2, Math.max(range.r1, sheet.rows.length - 1)) }));
  const [op, setOp] = useState<CondOp>(editing?.kind === 'rule' ? editing.op : initialOp ?? 'gt');
  const [v1, setV1] = useState(editing?.kind === 'rule' ? editing.value : '');
  const [v2, setV2] = useState(editing?.kind === 'rule' ? editing.value2 ?? '' : '');
  const [formula, setFormula] = useState(editing?.kind === 'formula' ? editing.formula : '=');
  const ownStyle = editing && (editing.kind === 'rule' || editing.kind === 'formula') ? editing.style : undefined;
  const known = ownStyle ? HIGHLIGHT_STYLES.findIndex(h => sameStyle(h.style, ownStyle)) : 0;
  // -1: the rule's own format (e.g. from an Excel file), kept unless another is picked
  const [styleIdx, setStyleIdx] = useState(ownStyle && known < 0 ? -1 : Math.max(0, known));
  const [scaleIdx, setScaleIdx] = useState(0);
  const [barColor, setBarColor] = useState(editing?.kind === 'bar' ? editing.color : '#638ec6');
  const needsValue = !['blank', 'notBlank', 'duplicate', 'unique', 'aboveAvg', 'belowAvg'].includes(op);
  const styleList = ownStyle && known < 0 ? [{ label: 'Format from the rule', style: ownStyle }, ...HIGHLIGHT_STYLES] : HIGHLIGHT_STYLES;
  const pickedStyle = styleIdx < 0 ? ownStyle! : HIGHLIGHT_STYLES[styleIdx].style;
  const ok = () => {
    const rg = parseRange(rangeText);
    if (!rg) { useStore.getState().toast('Enter a valid range like B2:B100.', 'error'); return; }
    let cf: CondFormat;
    const id = editing?.id ?? '';
    if (kind === 'rule') cf = { id, kind: 'rule', range: rg, op, value: op === 'top10' ? v1 || '10' : v1, value2: v2, style: pickedStyle };
    else if (kind === 'formula') {
      const f = formula.trim().startsWith('=') ? formula.trim() : '=' + formula.trim();
      if (f === '=') { useStore.getState().toast('Type a formula, such as =$C2>100.', 'error'); return; }
      try { parse(f.slice(1)); } catch (e) { useStore.getState().toast(`This formula has a problem: ${(e as Error).message}`, 'error'); return; }
      cf = { id, kind: 'formula', range: rg, formula: f, style: pickedStyle };
    } else if (kind === 'scale') { const p = SCALE_PRESETS[scaleIdx]; cf = { id, kind: 'scale', range: rg, min: p.min, mid: p.mid, max: p.max }; }
    else cf = { id, kind: 'bar', range: rg, color: barColor };
    const s = useStore.getState();
    if (editing) s.updateSheet(sheet.id, x => ({ ...x, condFormats: x.condFormats.map(y => (y.id === editing.id ? cf : y)) }), 'Edit rule');
    else { const { id: _id, ...input } = cf; s.addCondFormat(input); }
    onClose();
  };
  const styles = (
    <Field group label="Format with">
      <div className="grid grid-cols-1 gap-1">
        {styleList.map((h, i) => {
          const idx = styleList === HIGHLIGHT_STYLES ? i : i - 1;
          return <button type="button" key={i} onClick={() => setStyleIdx(idx)} className={cx('rounded border px-3 py-1.5 text-left text-sm', idx === styleIdx ? 'border-blue-500 ring-2 ring-blue-500/20' : 'border-slate-200')} style={{ background: h.style.bg, color: h.style.fc, fontWeight: h.style.b ? 700 : undefined, fontStyle: h.style.i ? 'italic' : undefined }}>{h.label}</button>;
        })}
      </div>
    </Field>
  );
  const tl = parseRange(rangeText);
  return (
    <Modal title={editing ? 'Edit formatting rule' : 'New formatting rule'} onClose={onClose} width={500} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={ok}>OK</Btn></>}>
      <div className="space-y-3">
        <Field label="Apply to"><TextInput value={rangeText} onChange={e => setRangeText(e.target.value)} className="font-mono" /></Field>
        <Field label="Rule type"><Select value={kind} onChange={v => setKind(v as RuleKind)} options={[{ value: 'rule', label: 'Format cells that…' }, { value: 'formula', label: 'Use a formula to determine which cells to format' }, { value: 'scale', label: 'Colour scale' }, { value: 'bar', label: 'Data bars' }]} /></Field>
        {kind === 'rule' && (
          <>
            <div className="flex gap-2">
              <Select value={op} onChange={v => setOp(v as CondOp)} options={RULE_OPS.map(o => ({ value: o, label: COND_LABEL[o] }))} />
              {needsValue && <TextInput autoFocus placeholder={op === 'top10' ? '10' : 'value'} value={v1} onChange={e => setV1(e.target.value)} />}
              {op === 'between' && <TextInput placeholder="and" value={v2} onChange={e => setV2(e.target.value)} />}
            </div>
            {styles}
          </>
        )}
        {kind === 'formula' && (
          <>
            <Field label="Format values where this formula is true" hint={<>Write it for the first cell, <b className="font-mono">{tl ? colToLetters(tl.c1) + (tl.r1 + 1) : 'the top-left cell'}</b>; it is copied to the other cells like a fill, so use <span className="font-mono">$</span> to keep a column or row fixed. For example <span className="font-mono">=$C2&gt;100</span>, <span className="font-mono">=MOD(ROW(),2)=0</span> or <span className="font-mono">=AND($B2="East",$D2&lt;0)</span>.</>}>
              <TextInput autoFocus value={formula} onChange={e => setFormula(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') ok(); }} className="font-mono" spellCheck={false} />
            </Field>
            {styles}
          </>
        )}
        {kind === 'scale' && (
          <div className="space-y-1">
            {SCALE_PRESETS.map((p, i) => (
              <button type="button" key={i} onClick={() => setScaleIdx(i)} className={cx('flex w-full items-center gap-3 rounded border px-3 py-1.5 text-sm', i === scaleIdx ? 'border-blue-500 ring-2 ring-blue-500/20' : 'border-slate-200')}>
                <span className="h-4 w-24 rounded" style={{ background: `linear-gradient(90deg, ${p.min}, ${p.mid ?? p.max}, ${p.max})` }} />{p.label}
              </button>
            ))}
          </div>
        )}
        {kind === 'bar' && (
          <div className="flex gap-2">
            {['#638ec6', '#63be7b', '#ffb628', '#f8696b', '#8e44ad', '#008aef'].map(c => (
              <button type="button" key={c} onClick={() => setBarColor(c)} className={cx('h-8 w-12 rounded border-2', barColor === c ? 'border-slate-800' : 'border-transparent')} style={{ background: `linear-gradient(90deg, ${c}, ${c}33)` }} />
            ))}
          </div>
        )}
      </div>
    </Modal>
  );
}

/** Conditional formatting → Manage rules: every rule on the sheet (or in the selection), in the order they are drawn. */
function ManageRulesDialog({ onClose }: { onClose: () => void }) {
  const { sheet, range } = useActive();
  const tables = useStore(s => s.wb.tables);
  const [scope, setScope] = useState<'selection' | 'sheet'>('sheet');
  const s = useStore.getState;
  const rules = sheet.condFormats.filter(cf => scope === 'sheet' || (cf.range.r1 <= range.r2 && cf.range.r2 >= range.r1 && cf.range.c1 <= range.c2 && cf.range.c2 >= range.c1));
  const bigTables = tables.filter(t => t.sheetId === sheet.id && t.big);
  const change = (fn: (cfs: CondFormat[]) => CondFormat[], label: string) => s().updateSheet(sheet.id, x => ({ ...x, condFormats: fn(x.condFormats) }), label);
  const move = (id: string, d: -1 | 1) => change(cfs => {
    const i = cfs.findIndex(x => x.id === id), j = i + d;
    if (i < 0 || j < 0 || j >= cfs.length) return cfs;
    const out = cfs.slice();
    [out[i], out[j]] = [out[j], out[i]];
    return out;
  }, 'Move rule');
  const setRange = (id: string, text: string) => {
    const rg = parseRange(text);
    if (!rg) { s().toast('Enter a valid range like B2:B100.', 'error'); return; }
    change(cfs => cfs.map(x => (x.id === id ? { ...x, range: rg } : x)), 'Rule range');
  };
  // a formula rule that reads other rows can't be worked out over a big table's rows
  const notOnBig = (cf: CondFormat) => cf.kind === 'formula' && bigTables.some(t => t.big && cf.range.c2 >= t.c1 && cf.range.c1 < t.c1 + t.big.columns.length && cf.range.r2 > t.headerRow && !bigFormulaSupported(t, cf, sheet.name));
  return (
    <Modal title="Conditional formatting rules" onClose={onClose} width={720} footer={<Btn variant="primary" onClick={onClose}>Close</Btn>}>
      <div className="mb-3 flex items-center gap-2">
        <span className="text-xs text-slate-600">Show rules for</span>
        <Select className="w-44" value={scope} onChange={v => setScope(v as 'sheet')} options={[{ value: 'sheet', label: 'This sheet' }, { value: 'selection', label: 'Current selection' }]} />
        <span className="flex-1" />
        <Btn size="sm" onClick={() => useUi.getState().open('condFormat', { back: true })}><Plus className="h-3.5 w-3.5" />New rule</Btn>
      </div>
      {!rules.length ? <p className="py-6 text-center text-sm text-slate-500">No rules {scope === 'sheet' ? 'on this sheet' : 'in the selection'}.</p> : (
        <div className="max-h-[50vh] overflow-auto rounded border border-slate-200">
          <table className="w-full text-sm">
            <thead className="sticky top-0 bg-slate-50 text-left text-xs text-slate-500"><tr><th className="px-2 py-1.5 font-medium">Rule (later rules are drawn over earlier ones)</th><th className="px-2 py-1.5 font-medium">Format</th><th className="px-2 py-1.5 font-medium">Applies to</th><th /></tr></thead>
            <tbody>
              {rules.map(cf => {
                const st = cf.kind === 'rule' || cf.kind === 'formula' ? cf.style : undefined;
                return (
                  <tr key={cf.id} className="border-t border-slate-100 align-middle">
                    <td className="max-w-[300px] px-2 py-1.5">
                      <div className={cx('truncate', cf.kind === 'formula' && 'font-mono text-xs')} title={cfDescription(cf)}>{cfDescription(cf)}</div>
                      {notOnBig(cf) && <div className="text-[11px] text-amber-700">Not applied to the big table's rows: the formula reads other rows.</div>}
                    </td>
                    <td className="px-2 py-1.5">
                      {st ? <span className="inline-block rounded border border-slate-200 px-2 py-0.5 text-xs" style={{ background: st.bg, color: st.fc, fontWeight: st.b ? 700 : undefined, fontStyle: st.i ? 'italic' : undefined }}>AaBbCc</span>
                        : cf.kind === 'bar' ? <span className="inline-block h-3 w-12 rounded-sm" style={{ background: `linear-gradient(90deg, ${cf.color}, ${cf.color}33)` }} />
                        : cf.kind === 'scale' ? <span className="inline-block h-3 w-12 rounded-sm" style={{ background: `linear-gradient(90deg, ${cf.min}, ${cf.mid ?? cf.max}, ${cf.max})` }} /> : null}
                    </td>
                    <td className="px-2 py-1.5"><TextInput key={rangeToA1(cf.range)} defaultValue={rangeToA1(cf.range)} aria-label="Applies to" className="h-7 w-32 font-mono text-xs" onBlur={e => { if (e.target.value !== rangeToA1(cf.range)) setRange(cf.id, e.target.value); }} onKeyDown={e => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur(); }} /></td>
                    <td className="whitespace-nowrap px-1 py-1.5 text-right">
                      {cf.kind !== 'icons' && <button type="button" title="Edit rule" className="rounded p-1 text-slate-500 hover:bg-slate-100" onClick={() => useUi.getState().open('condFormat', { edit: cf.id, back: true })}><Pencil className="h-3.5 w-3.5" /></button>}
                      <button type="button" title="Move up" className="rounded p-1 text-slate-500 hover:bg-slate-100" onClick={() => move(cf.id, -1)}><ArrowUp className="h-3.5 w-3.5" /></button>
                      <button type="button" title="Move down" className="rounded p-1 text-slate-500 hover:bg-slate-100" onClick={() => move(cf.id, 1)}><ArrowDown className="h-3.5 w-3.5" /></button>
                      <button type="button" title="Delete rule" className="rounded p-1 text-slate-400 hover:text-red-600" onClick={() => change(cfs => cfs.filter(x => x.id !== cf.id), 'Delete rule')}><Trash2 className="h-3.5 w-3.5" /></button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </Modal>
  );
}

// ── Insert function ───────────────────────────────────────────────────────

function InsertFunctionDialog({ onClose }: { onClose: () => void }) {
  const [q, setQ] = useState('');
  const [cat, setCat] = useState('Most used');
  const [sel, setSel] = useState('SUM');
  const all = useMemo(() => allFunctionNames(), []);
  const list = useMemo(() => {
    const ql = q.trim().toLowerCase();
    let names = cat === 'All' ? all : cat === 'Most used' ? ['SUM', 'AVERAGE', 'COUNT', 'IF', 'XLOOKUP', 'VLOOKUP', 'SUMIFS', 'COUNTIFS', 'ROUND', 'TEXT', 'IFERROR', 'MAX', 'MIN', 'CONCAT', 'TODAY'] : Object.values(FUNCTION_HELP).filter(f => f.cat === cat).map(f => f.name);
    if (ql) {
      // plain words first ("running total" → SCAN), then names and descriptions that contain the text
      const ideas = suggestFunctions(ql, 8).map(i => i.fn);
      const plain = all.filter(n => !ideas.includes(n) && (n.toLowerCase().includes(ql) || FUNCTION_HELP[n]?.desc.toLowerCase().includes(ql)));
      names = [...ideas, ...plain];
    }
    return names;
  }, [q, cat, all]);
  // typing picks the best match, so Insert does what the words asked for
  useEffect(() => { if (q.trim() && list.length) setSel(list[0]); }, [q, list]);
  const help = FUNCTION_HELP[sel];
  const insert = () => {
    const s = useStore.getState();
    const ed = useEdit.getState();
    const a = s.selectedRange();
    const bb = bigBridge(s.activeSheetId);
    if (bb) { bb.type(`=${sel}(`); onClose(); return; }
    if (ed.active) { const t = ed.text.slice(0, ed.caret) + sel + '(' + ed.text.slice(ed.caret); ed.setText(t, ed.caret + sel.length + 1); }
    else ed.start(s.activeSheetId, a.r1, a.c1, `=${sel}(`, 'edit');
    onClose();
  };
  return (
    <Modal title="Insert function" onClose={onClose} width={620} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={insert}>Insert</Btn></>}>
      <div className="mb-3 flex gap-2">
        <TextInput autoFocus placeholder="Name or plain words, e.g. 'lookup' or 'percent of total'" value={q} onChange={e => setQ(e.target.value)} />
        <Select className="w-44" value={cat} onChange={setCat} options={['Most used', ...FUNCTION_CATEGORIES, ...(Object.values(FUNCTION_HELP).some(f => f.cat === 'Plug-in') ? ['Plug-in'] : []), 'All'].map(c => ({ value: c, label: c }))} />
      </div>
      <div className="grid grid-cols-[200px_1fr] gap-4">
        <div className="h-72 overflow-auto rounded border border-slate-200">
          {list.map(n => (
            <button type="button" key={n} onClick={() => setSel(n)} onDoubleClick={insert} className={cx('block w-full px-3 py-1 text-left font-mono text-sm', n === sel ? 'bg-blue-600 text-white' : 'hover:bg-slate-100')}>{n}</button>
          ))}
          {!list.length && <p className="p-3 text-sm text-slate-500">No matching functions.</p>}
        </div>
        <div className="text-sm">
          <div className="font-mono font-semibold text-slate-900">{help?.sig ?? `${sel}(…)`}</div>
          <p className="mt-2 text-slate-600">{help?.desc ?? 'Excel-compatible function.'}</p>
          {help && <p className="mt-3 text-xs text-slate-400">Category: {help.cat}</p>}
        </div>
      </div>
    </Modal>
  );
}

// ── Goal seek ────────────────────────────────────────────────────────────

function GoalSeekDialog({ onClose }: { onClose: () => void }) {
  const { range } = useActive();
  const [setCell, setSetCell] = useState(`${colToLetters(range.c1)}${range.r1 + 1}`);
  const [target, setTarget] = useState('');
  const [changing, setChanging] = useState('');
  const [status, setStatus] = useState<string | null>(null);
  const run = () => {
    const goal = Number(target.replace(/,/g, '').replace(/%$/, '')) / (/%$/.test(target.trim()) ? 100 : 1);
    if (!setCell.trim() || !changing.trim() || !target.trim() || isNaN(goal)) { setStatus('Enter a formula cell, a numeric target and an input cell.'); return; }
    // tried on a scratch copy of the calculation; only the answer is written to the sheet
    setStatus(goalSeekAndKeep(setCell, goal, changing).message);
  };
  return (
    <Modal title="Goal seek" onClose={onClose} width={420} footer={<><Btn onClick={onClose}>Close</Btn><Btn variant="primary" onClick={run}>Solve</Btn></>}>
      <div className="space-y-3">
        <p className="text-sm text-slate-600">Find the input value that makes a formula reach a target.</p>
        <Field label="Set cell (formula)"><TextInput value={setCell} onChange={e => setSetCell(e.target.value.toUpperCase())} className="font-mono" /></Field>
        <Field label="To value"><TextInput value={target} onChange={e => setTarget(e.target.value)} inputMode="decimal" /></Field>
        <Field label="By changing cell"><TextInput value={changing} onChange={e => setChanging(e.target.value.toUpperCase())} className="font-mono" placeholder="e.g. B2" /></Field>
        {status && <p className="rounded bg-slate-50 px-3 py-2 text-sm text-slate-700">{status}</p>}
      </div>
    </Modal>
  );
}

// ── Remove duplicates / text to columns / create table / go to ──────────

function RemoveDuplicatesDialog({ onClose }: { onClose: () => void }) {
  const { sheet } = useActive();
  const init = useMemo(() => dataRegion(), []);
  const [hasHeader, setHasHeader] = useState(init.hasHeader);
  const cols = Array.from({ length: init.range.c2 - init.range.c1 + 1 }, (_, i) => init.range.c1 + i);
  const [checked, setChecked] = useState(new Set(cols));
  const run = () => {
    const n = useStore.getState().removeDuplicates(init.range, [...checked], hasHeader);
    if (n < 0) { onClose(); return; }
    useStore.getState().toast(n ? `Removed ${n} duplicate row${n > 1 ? 's' : ''}.` : 'No duplicates found.', n ? 'success' : 'info');
    onClose();
  };
  return (
    <Modal title="Remove duplicates" onClose={onClose} width={420} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={run} disabled={!checked.size}>Remove</Btn></>}>
      <p className="mb-2 text-sm text-slate-600">Range <b className="font-mono">{rangeToA1(init.range)}</b>. Rows with the same values in the checked columns are removed (the first is kept).</p>
      <Checkbox checked={hasHeader} onChange={setHasHeader} label="My data has headers" />
      <div className="mt-2 max-h-56 space-y-1 overflow-auto rounded border border-slate-200 p-2">
        {cols.map(c => <div key={c}><Checkbox checked={checked.has(c)} onChange={b => setChecked(prev => { const n = new Set(prev); if (b) n.add(c); else n.delete(c); return n; })} label={hasHeader ? String(getRaw(sheet, init.range.r1, c) ?? colToLetters(c)) : `Column ${colToLetters(c)}`} /></div>)}
      </div>
    </Modal>
  );
}

function TextToColumnsDialog({ onClose }: { onClose: () => void }) {
  const { sheet, range } = useActive();
  const [delim, setDelim] = useState(',');
  const [other, setOther] = useState('');
  const d = delim === 'other' ? other : delim;
  const sample = String(getRaw(sheet, range.r1, range.c1) ?? '');
  return (
    <Modal title="Text to columns" onClose={onClose} width={440} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" disabled={!d} onClick={() => { useStore.getState().textToColumns({ ...range, c2: range.c1, r2: Math.min(range.r2, sheet.rows.length - 1) }, d); onClose(); }}>Split</Btn></>}>
      <p className="mb-3 text-sm text-slate-600">Splits the text in column {colToLetters(range.c1)} of the selection into the columns to its right (existing values there are overwritten).</p>
      <Field label="Delimiter">
        <Select value={delim} onChange={setDelim} options={[{ value: ',', label: 'Comma' }, { value: '\t', label: 'Tab' }, { value: ';', label: 'Semicolon' }, { value: ' ', label: 'Space' }, { value: '-', label: 'Dash' }, { value: '/', label: 'Slash' }, { value: 'other', label: 'Other…' }]} />
      </Field>
      {delim === 'other' && <div className="mt-2"><TextInput value={other} onChange={e => setOther(e.target.value)} placeholder="Delimiter" /></div>}
      {sample && d && <div className="mt-3 flex flex-wrap gap-1 text-xs">{sample.split(d).map((p, i) => <span key={i} className="rounded bg-slate-100 px-2 py-1">{p}</span>)}</div>}
    </Modal>
  );
}

function CreateTableDialog({ onClose }: { onClose: () => void }) {
  const { sheet } = useActive();
  const init = useMemo(() => dataRegion(), []);
  const [text, setText] = useState(rangeToA1(init.range));
  const [name, setName] = useState('');

  // Auto-detect whether the first row appears to be headers (all non-empty strings, distinct from row below)
  // or raw data (contains numbers, dates, formulas, or mostly blank)
  const detectHeaders = (rangeStr: string): boolean => {
    const rg = parseRange(rangeStr);
    if (!rg) return true;
    const r = normRange(rg);
    let numCount = 0;
    let emptyCount = 0;
    const totalCols = r.c2 - r.c1 + 1;
    for (let c = r.c1; c <= r.c2; c++) {
      const v = sheet.rows[r.r1]?.[c];
      if (v === null || v === undefined || v === '') emptyCount++;
      else if (typeof v === 'number') numCount++;
    }
    // If first row has numbers or is more than half empty, it is data rather than a header row
    if (numCount > 0 || emptyCount > totalCols / 2) return false;
    return true;
  };

  const [hasHeaders, setHasHeaders] = useState(() => detectHeaders(rangeToA1(init.range)));

  const handleRangeChange = (val: string) => {
    setText(val);
    setHasHeaders(detectHeaders(val));
  };

  const create = () => {
    const rg = parseRange(text);
    if (!rg) { useStore.getState().toast('Enter a valid range like A1:F200.', 'error'); return; }
    const t = useStore.getState().createTable(sheet.id, normRange(rg), name || undefined, hasHeaders);
    if (t) { useStore.getState().toast(`Created table ${t.name}. Use it in formulas as ${t.name}[Column], in pivots and in reports.`, 'success'); onClose(); }
  };
  return (
    <Modal title="Create table" onClose={onClose} width={440} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={create}>Create</Btn></>}>
      {/* Enter creates the table, as OK does in Excel's Create Table box */}
      <div className="space-y-3" onKeyDown={e => { if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) { e.preventDefault(); create(); } }}>
        <p className="text-sm text-slate-600">Tables give your data a name and typed columns. They grow automatically when you add rows, and they feed pivots and reports.</p>
        <Field label="Range"><TextInput autoFocus onFocus={e => e.currentTarget.select()} value={text} onChange={e => handleRangeChange(e.target.value)} className="font-mono" /></Field>
        <Field label="Table name (optional)"><TextInput value={name} onChange={e => setName(e.target.value)} placeholder={sheet.name.replace(/[^A-Za-z0-9_]/g, '_')} /></Field>
        <div className="pt-1">
          <Checkbox checked={hasHeaders} onChange={setHasHeaders} label="My table has headers" />
          <p className="mt-1 text-xs text-slate-500">
            {hasHeaders
              ? 'First row in the range will be used as column names.'
              : 'Data begins immediately; header row (Column1, Column2…) will be created automatically.'}
          </p>
        </div>
      </div>
    </Modal>
  );
}

function GoToDialog({ onClose }: { onClose: () => void }) {
  const [text, setText] = useState('');
  const tables = useStore(s => s.wb.tables);
  const go = async (ref: string) => {
    const s = useStore.getState();
    const v = ref.trim();
    if (!v) return;
    const t = tables.find(x => x.name.toLowerCase() === v.toLowerCase());
    if (t) { s.setActiveSheet(t.sheetId); s.select(t.sheetId, { r: t.headerRow, c: t.c1 }, { r: t.endRow, c: t.c2 }); onClose(); requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:reveal'))); return; }
    const bang = v.lastIndexOf('!');
    let sid = s.activeSheetId;
    if (bang > 0) { const sh = s.wb.sheets.find(x => x.name.toLowerCase() === v.slice(0, bang).replace(/^'|'$/g, '').toLowerCase()); if (!sh) { s.toast('Unknown sheet.', 'error'); return; } sid = sh.id; s.setActiveSheet(sid); }
    const rg = parseRange(bang > 0 ? v.slice(bang + 1) : v);
    if (rg) {
      s.growSheet(sid, rg.r1 + 50, rg.c1 + 5);
      s.select(sid, { r: rg.r1, c: rg.c1 }, { r: Math.min(rg.r2, rg.r1 + 100000), c: rg.c2 });
      onClose();
      requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:reveal')));
      return;
    }

    // Smart search for values/IDs
    const bb = bigBridge(sid);
    if (bb?.findAndGo) {
      s.toast(`Searching for "${v}" across records…`, 'info');
      const found = await bb.findAndGo(v);
      if (found) { onClose(); return; }
    }
    const hits = (await import('../../engine/findReplace')).findAll(s.wb, v, { matchCase: false, whole: false, regex: false, scope: 'sheet', lookIn: 'values', sheetId: sid, selection: { r1: 0, c1: 0, r2: 0, c2: 0 } }, (id, r, c) => s.engine.getValue(id, r, c));
    if (Array.isArray(hits) && hits.length > 0) {
      s.select(hits[0].sheetId, { r: hits[0].r, c: hits[0].c });
      onClose();
      requestAnimationFrame(() => window.dispatchEvent(new Event('meebi:reveal')));
      return;
    }
    s.toast(`No match found for "${v}".`, 'info');
  };
  return (
    <Modal title="Go to" onClose={onClose} width={380} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={() => void go(text)}>Go</Btn></>}>
      <Field label="Reference"><TextInput autoFocus value={text} onChange={e => setText(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') void go(text); }} placeholder="e.g. B12, Sheet2!A1:D20, Sales, or any ID/value" /></Field>
      {tables.length > 0 && <div className="mt-3 flex flex-wrap gap-1">{tables.map(t => <button type="button" key={t.id} onClick={() => void go(t.name)} className="rounded bg-slate-100 px-2 py-1 text-xs hover:bg-slate-200">{t.name}</button>)}</div>}
    </Modal>
  );
}

export const SHORTCUTS: [string, string][] = [
  ['Arrow keys', 'Move; with Shift to extend the selection'], ['Ctrl + Arrow', 'Jump to the edge of the data (Shift extends)'], ['Home / Ctrl + Home / Ctrl + End', 'Row start / A1 / last used cell'],
  ['Page Up / Down', 'Move one screen'], ['Ctrl + Page Up / Down', 'Previous / next sheet'], ['Enter / Tab', 'Commit and move down / right'],
  ['F2', 'Edit the active cell'], ['F4 (editing)', 'Toggle $ absolute references'], ['F4', 'Repeat last action'], ['Esc', 'Cancel editing'],
  ['Alt + Enter', 'New line in a cell'], ['Ctrl + Enter', 'Fill the whole selection with the entry'], ['Ctrl + D', 'Fill down'],
  ['Ctrl + R / Ctrl + H', 'Find and replace'], ['Ctrl + Shift + R / F9', 'Recalculate and refresh workbook'],
  ['Ctrl + Alt + H / Ctrl + Alt + Shift + H', 'Apply cell styling to all headers (sheet / all sheets)'],
  ['Ctrl + Alt + D / Ctrl + Alt + Shift + D', 'Apply cell styling to all data cells (sheet / all sheets)'],
  ['Ctrl + E', 'Flash Fill'], ["Ctrl + '", 'Copy the formula from the cell above'], ['Ctrl + Shift + "', 'Copy the value from the cell above'],
  ['Ctrl + ; / Ctrl + Shift + :', "Insert today's date / current time"], ['Alt + =', 'AutoSum'], ['Alt + Down', 'Open a validation dropdown'],
  ['Ctrl + C / X / V', 'Copy / cut / paste'], ['Ctrl + Z / Y', 'Undo / redo'], ['Delete', 'Clear contents'],
  ['Ctrl + B / I / U / 5', 'Bold / italic / underline / strikethrough'], ['Ctrl + 1', 'Format cells'],
  ['Ctrl + Shift + $ % # @ ! ~ ^', 'Currency / percent / date / time / number / general / scientific'], ['Ctrl + Shift + & / _', 'Outline border / remove borders'],
  ['Ctrl + 9 / 0', 'Hide rows / columns'], ['Ctrl + Shift + ( / )', 'Unhide rows / columns'], ['Ctrl + + / -', 'Insert / delete rows, columns or cells (shift down or right)'],
  ['Ctrl + Space / Shift + Space', 'Select column / row'], ['Ctrl + A / Ctrl + Shift + Space', 'Select the data (press again for the whole sheet)'], ['Ctrl + Shift + *', 'Select the current region'],
  ['Ctrl + F / G', 'Find / go to'], ['Ctrl + K', 'Insert link'], ['Shift + F2', 'Add or edit a note'],
  ['Ctrl + T', 'Create table'], ['Ctrl + Shift + L', 'Toggle filter'], ['Ctrl + [ / ]', 'Trace precedents / dependents'],
  ['Ctrl + `', 'Show formulas'], ['F9', 'Recalculate'], ['Shift + F11', 'New sheet'], ['Alt + F1', 'Insert a chart of the selection'], ['F11', 'Chart on a new sheet'], ['Tab … Enter', 'Type across a row, then return to its first column'], ['Ctrl + Backspace', 'Scroll to the active cell'],
  ['Ctrl + 2 / 3 / 4', 'Bold / italic / underline'], ['Ctrl + Shift + F', 'Format cells (font)'], ['Ctrl + .', 'Next corner of the selection'],
  ['Shift + Backspace', 'Select only the active cell'], ['F8 / Shift + F8', 'Extend selection / add to selection mode'], ['End, then an arrow', 'Jump to the edge of the data'],
  ['Alt + Page Up / Down', 'One screen left / right'], ['Ctrl + Shift + O', 'Select cells with notes or comments'], ['Ctrl + Shift + T', 'Table total row on / off'],
  ['Ctrl + Shift + arrows (in a formula)', 'Point at a range to the edge of the data'], ['Ctrl + Shift + A (in a formula)', 'Fill in the argument names'], ['Ctrl + Delete (editing)', 'Delete to the end of the line'],
  ['Alt + H / N / P / M / A / R / W / L', 'Home / Insert / Page Layout / Formulas / Data / Review / View / Developer tab'], ['Alt + Q', 'Search for a command'],
  ['F10', 'Go to the ribbon (arrows move, Esc returns)'], ['Ctrl + F1', 'Show or hide the ribbon'], ['Ctrl + Shift + F1', 'Full screen'], ['F6 / Shift + F6', 'Move between sheet, formula bar, ribbon and tabs'],
  ['F3 / Shift + F3', 'Names / insert function'], ['F5', 'Go to'], ['F7', 'Check spelling and data (Data Doctor)'], ['F12', 'Save as'], ['Alt + F5', 'Refresh all queries'],
  ['Alt + F8 / Alt + F11', 'Macros'], ['Alt + F12', 'Power Query editor'], ['Ctrl + Shift + G', 'Workbook statistics'], ['Ctrl + Q', 'Quick analysis'], ['Ctrl + Alt + = / -', 'Zoom in / out'],
  ['Ctrl + Shift + F2', 'Add a comment'], ['Alt + Shift + F1', 'New sheet'],
  ['Ctrl + S / O / P', 'Save / open / print'], ['Your own', 'Assign any Ctrl/Alt shortcut to a macro (Developer > Macros)'],
];

export { isError, isDateFormat };
