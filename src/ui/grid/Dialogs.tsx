import { Fragment, useEffect, useMemo, useState } from 'react';
import { Plus, Trash2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Modal, Btn, TextInput, Select, Field, Checkbox, ColorGrid, cx } from '../common';
import { FORMAT_PRESETS, formatValue, isDateFormat } from '../../engine/format';
import { currencyFormat, parseCurrencyFormat, defaultCurrencyCode, currencyByCode } from '../../engine/currency';
import { CurrencySelect } from './CurrencyPicker';
import { getStyle, currentRegion, getRaw, setCells } from '../../engine/workbook';
import { parseRange, rangeToA1, colToLetters, parseA1, normRange } from '../../engine/address';
import { FUNCTION_HELP, FUNCTION_CATEGORIES } from '../../engine/formula/help';
import { allFunctionNames } from '../../engine/formula/functions';
import { suggestFunctions } from '../../engine/formula/intent';
import { COND_LABEL } from '../../engine/model';
import { HIGHLIGHT_STYLES, SCALE_PRESETS } from './condFormat';
import { useEdit } from './edit';
import type { CellStyle, CondOp, Range, Value, HAlign, VAlign } from '../../engine/types';
import { isError } from '../../engine/types';
import { isFormula } from '../../engine/formula/parser';

export function GridDialogs() {
  const dialog = useUi(s => s.dialog);
  if (!dialog) return null;
  const close = () => useUi.getState().close();
  switch (dialog.kind) {
    case 'formatCells': return <FormatCellsDialog onClose={close} />;
    case 'find': case 'replace': return <FindDialog replace={dialog.kind === 'replace'} onClose={close} />;
    case 'sort': return <SortDialog onClose={close} payload={dialog.payload as { asc?: boolean; quick?: boolean } | undefined} />;
    case 'condFormat': return <CondFormatDialog onClose={close} initialOp={(dialog.payload as { op?: CondOp } | undefined)?.op} />;
    case 'insertFunction': return <InsertFunctionDialog onClose={close} />;
    case 'goalSeek': return <GoalSeekDialog onClose={close} />;
    case 'removeDuplicates': return <RemoveDuplicatesDialog onClose={close} />;
    case 'textToColumns': return <TextToColumnsDialog onClose={close} />;
    case 'createTable': return <CreateTableDialog onClose={close} />;
    case 'goTo': return <GoToDialog onClose={close} />;
    case 'shortcuts': return <ShortcutsDialog onClose={close} />;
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

// ── Format cells ─────────────────────────────────────────────────────────

function FormatCellsDialog({ onClose }: { onClose: () => void }) {
  const { sheet, range } = useActive();
  const cur = getStyle(sheet, range.r1, range.c1) ?? {};
  const [tab, setTab] = useState<'Number' | 'Alignment' | 'Font' | 'Border' | 'Fill'>('Number');
  const [st, setSt] = useState<CellStyle>({ ...cur });
  const sample = useStore.getState().engine.getValue(sheet.id, range.r1, range.c1);
  const preview = formatValue(typeof sample === 'number' ? sample : 1234.5678, st.nf).text;
  const previewNeg = formatValue(-(typeof sample === 'number' ? Math.abs(sample) : 1234.5678), st.nf);
  const patch = (p: Partial<CellStyle>) => setSt(prev => ({ ...prev, ...p }));
  const curFmt = parseCurrencyFormat(st.nf);
  const defCode = defaultCurrencyCode(useStore.getState().wb.settings);
  const apply = () => {
    const out: Partial<CellStyle> = { ...st };
    for (const k of ['b', 'i', 'u', 's', 'fc', 'bg', 'fs', 'ff', 'ha', 'va', 'wrap', 'nf', 'bd', 'indent'] as (keyof CellStyle)[]) if (!(k in st)) (out as Record<string, unknown>)[k] = undefined;
    if (out.nf === 'General') out.nf = undefined;
    useStore.getState().styleRange(sheet.id, range, out);
    onClose();
  };
  return (
    <Modal title="Format cells" onClose={onClose} width={560} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={apply}>OK</Btn></>}>
      <div className="mb-4 flex gap-1 border-b border-slate-200">
        {(['Number', 'Alignment', 'Font', 'Border', 'Fill'] as const).map(t => (
          <button type="button" key={t} onClick={() => setTab(t)} className={cx('-mb-px border-b-2 px-3 py-1.5 text-sm', tab === t ? 'border-blue-600 font-medium text-blue-700' : 'border-transparent text-slate-600 hover:text-slate-900')}>{t}</button>
        ))}
      </div>
      {tab === 'Number' && (
        <div className="grid grid-cols-[180px_1fr] gap-4">
          <div className="max-h-80 overflow-auto rounded border border-slate-200">
            {FORMAT_PRESETS.slice(0, 3).map(p => (
              <button type="button" key={p.code} onClick={() => patch({ nf: p.code })} className={cx('block w-full px-3 py-1.5 text-left text-sm', !curFmt && (st.nf ?? 'General') === p.code ? 'bg-blue-600 text-white' : 'hover:bg-slate-100')}>{p.label}</button>
            ))}
            {(['Currency', 'Accounting'] as const).map(k => (
              <button type="button" key={k} onClick={() => patch({ nf: currencyFormat({ code: curFmt?.code ?? defCode, decimals: curFmt?.decimals, lakh: curFmt?.lakh, accounting: k === 'Accounting' }) })}
                className={cx('block w-full px-3 py-1.5 text-left text-sm', curFmt && !!curFmt.accounting === (k === 'Accounting') ? 'bg-blue-600 text-white' : 'hover:bg-slate-100')}>{k}</button>
            ))}
            {FORMAT_PRESETS.slice(3).map(p => (
              <button type="button" key={p.code} onClick={() => patch({ nf: p.code })} className={cx('block w-full px-3 py-1.5 text-left text-sm', !curFmt && (st.nf ?? 'General') === p.code ? 'bg-blue-600 text-white' : 'hover:bg-slate-100')}>{p.label}</button>
            ))}
          </div>
          <div className="space-y-3">
            <Field group label="Sample"><div className="flex justify-between gap-3 rounded border border-slate-200 bg-slate-50 px-3 py-2 font-mono text-sm"><span>{preview || ' '}</span>{curFmt && <span style={{ color: previewNeg.color }}>{previewNeg.text}</span>}</div></Field>
            {curFmt && (
              <div className="grid grid-cols-2 gap-3 rounded-lg border border-slate-200 p-3">
                <div className="col-span-2"><Field label="Currency"><CurrencySelect value={curFmt.code} onChange={code => patch({ nf: currencyFormat({ ...curFmt, code, decimals: undefined }) })} /></Field></div>
                <Field label="Decimal places"><TextInput type="number" min={0} max={8} value={curFmt.decimals ?? 2} onChange={e => patch({ nf: currencyFormat({ ...curFmt, decimals: Math.max(0, Math.min(8, +e.target.value || 0)) }) })} /></Field>
                <Field label="Show as"><Select value={curFmt.display ?? 'symbol'} onChange={v => patch({ nf: currencyFormat({ ...curFmt, display: v as 'symbol' | 'code' }) })} options={[{ value: 'symbol', label: `Symbol (${currencyByCode(curFmt.code)?.symbol.trim() ?? curFmt.code})` }, { value: 'code', label: `Code (${curFmt.code})` }]} /></Field>
                {!curFmt.accounting && <Field label="Negative numbers"><Select value={curFmt.negative ?? 'minus'} onChange={v => patch({ nf: currencyFormat({ ...curFmt, negative: v as 'minus' }) })} options={[{ value: 'minus', label: '-1,234.10' }, { value: 'red', label: '-1,234.10 in red' }, { value: 'parens', label: '(1,234.10)' }, { value: 'redParens', label: '(1,234.10) in red' }]} /></Field>}
                <div className="flex items-end pb-1"><Checkbox checked={!!curFmt.lakh} onChange={b => patch({ nf: currencyFormat({ ...curFmt, lakh: b }) })} label="Lakh grouping (12,34,567)" /></div>
              </div>
            )}
            <Field label="Format code" hint={<>Excel format codes, e.g. <code>#,##0.00</code>, <code>"₹"#,##,##0</code>, <code>dd-mmm-yyyy</code>, <code>0.0%</code>, <code>#,##0;[Red]-#,##0</code></>}>
              <TextInput value={st.nf ?? 'General'} onChange={e => patch({ nf: e.target.value })} className="font-mono" />
            </Field>
          </div>
        </div>
      )}
      {tab === 'Alignment' && (
        <div className="grid grid-cols-2 gap-4">
          <Field label="Horizontal"><Select value={st.ha ?? ''} onChange={v => patch({ ha: (v || undefined) as HAlign | undefined })} options={[{ value: '', label: 'General' }, { value: 'left', label: 'Left' }, { value: 'center', label: 'Center' }, { value: 'right', label: 'Right' }]} /></Field>
          <Field label="Vertical"><Select value={st.va ?? ''} onChange={v => patch({ va: (v || undefined) as VAlign | undefined })} options={[{ value: '', label: 'Bottom' }, { value: 'middle', label: 'Middle' }, { value: 'top', label: 'Top' }]} /></Field>
          <Field label="Indent"><TextInput type="number" min={0} max={15} value={st.indent ?? 0} onChange={e => patch({ indent: +e.target.value || undefined })} /></Field>
          <div className="flex items-end pb-1"><Checkbox checked={!!st.wrap} onChange={b => patch({ wrap: b || undefined })} label="Wrap text" /></div>
        </div>
      )}
      {tab === 'Font' && (
        <div className="grid grid-cols-2 gap-4">
          <Field label="Font"><Select value={st.ff ?? ''} onChange={v => patch({ ff: v || undefined })} options={[{ value: '', label: 'Inter (default)' }, ...['Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Verdana'].map(f => ({ value: f, label: f }))]} /></Field>
          <Field label="Size"><TextInput type="number" min={6} max={72} value={st.fs ?? 11} onChange={e => patch({ fs: +e.target.value === 11 ? undefined : +e.target.value })} /></Field>
          <div className="col-span-2 flex flex-wrap gap-4">
            <Checkbox checked={!!st.b} onChange={b => patch({ b: b || undefined })} label={<b>Bold</b>} />
            <Checkbox checked={!!st.i} onChange={b => patch({ i: b || undefined })} label={<i>Italic</i>} />
            <Checkbox checked={!!st.u} onChange={b => patch({ u: b || undefined })} label={<u>Underline</u>} />
            <Checkbox checked={!!st.s} onChange={b => patch({ s: b || undefined })} label={<s>Strikethrough</s>} />
          </div>
          <Field group label="Colour"><ColorGrid noneLabel="Automatic" onPick={c => patch({ fc: c })} /></Field>
          <Field group label="Preview"><div className="flex h-16 items-center justify-center rounded border border-slate-200" style={{ color: st.fc, fontWeight: st.b ? 700 : 400, fontStyle: st.i ? 'italic' : undefined, textDecoration: [st.u && 'underline', st.s && 'line-through'].filter(Boolean).join(' '), fontFamily: st.ff, fontSize: (st.fs ?? 11) * 1.2 }}>AaBbCc 123</div></Field>
        </div>
      )}
      {tab === 'Border' && (
        <div className="space-y-3">
          <div className="flex flex-wrap gap-2">
            <Btn size="sm" onClick={() => patch({ bd: { t: '#000000', r: '#000000', b: '#000000', l: '#000000' } })}>All sides</Btn>
            <Btn size="sm" onClick={() => patch({ bd: { ...(st.bd || {}), b: '#000000' } })}>Bottom</Btn>
            <Btn size="sm" onClick={() => patch({ bd: { ...(st.bd || {}), t: '#000000' } })}>Top</Btn>
            <Btn size="sm" onClick={() => patch({ bd: { ...(st.bd || {}), l: '#000000' } })}>Left</Btn>
            <Btn size="sm" onClick={() => patch({ bd: { ...(st.bd || {}), r: '#000000' } })}>Right</Btn>
            <Btn size="sm" onClick={() => patch({ bd: undefined })}>None</Btn>
          </div>
          <div className="mx-auto flex h-20 w-40 items-center justify-center bg-white text-xs text-slate-500" style={{ borderTop: `2px solid ${st.bd?.t ?? '#e2e8f0'}`, borderRight: `2px solid ${st.bd?.r ?? '#e2e8f0'}`, borderBottom: `2px solid ${st.bd?.b ?? '#e2e8f0'}`, borderLeft: `2px solid ${st.bd?.l ?? '#e2e8f0'}` }}>Text</div>
          <p className="text-xs text-slate-500">Tip: Home &gt; Borders &gt; Outside borders draws a box around a whole range.</p>
        </div>
      )}
      {tab === 'Fill' && (
        <div className="flex items-start gap-6">
          <ColorGrid noneLabel="No fill" onPick={c => patch({ bg: c })} />
          <div className="h-16 w-32 rounded border border-slate-200" style={{ background: st.bg }} />
        </div>
      )}
    </Modal>
  );
}

// ── Find & replace ───────────────────────────────────────────────────────

function FindDialog({ replace, onClose }: { replace: boolean; onClose: () => void }) {
  const [find, setFind] = useState('');
  const [rep, setRep] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [whole, setWhole] = useState(false);
  const [allSheets, setAllSheets] = useState(false);
  const [results, setResults] = useState<{ sid: string; sheet: string; r: number; c: number; text: string }[] | null>(null);
  const [idx, setIdx] = useState(-1);

  const search = () => {
    const s = useStore.getState();
    const out: { sid: string; sheet: string; r: number; c: number; text: string }[] = [];
    const needle = matchCase ? find : find.toLowerCase();
    for (const sh of s.wb.sheets) {
      if (!allSheets && sh.id !== s.activeSheetId) continue;
      sh.rows.forEach((row, r) => row?.forEach((raw, c) => {
        if (raw === null) return;
        const v = s.engine.getValue(sh.id, r, c);
        const text = formatValue(v, getStyle(sh, r, c)?.nf).text;
        const hay = matchCase ? text : text.toLowerCase();
        const rawText = matchCase ? String(raw) : String(raw).toLowerCase();
        if (whole ? hay === needle : hay.includes(needle) || rawText.includes(needle)) out.push({ sid: sh.id, sheet: sh.name, r, c, text });
      }));
    }
    setResults(out);
    return out;
  };
  const goTo = (i: number, list = results ?? []) => {
    const hit = list[i];
    if (!hit) return;
    const s = useStore.getState();
    if (s.activeSheetId !== hit.sid) s.setActiveSheet(hit.sid);
    s.select(hit.sid, { r: hit.r, c: hit.c });
    setIdx(i);
  };
  const next = () => { const list = results ?? search(); if (!list.length) { useStore.getState().toast(`Couldn't find "${find}".`, 'info'); return; } goTo((idx + 1) % list.length, list); };
  const replaceAll = () => {
    const n = useStore.getState().findReplace(find, rep, { matchCase, whole, allSheets });
    useStore.getState().toast(n ? `Replaced ${n} occurrence${n > 1 ? 's' : ''}.` : `Couldn't find "${find}".`, n ? 'success' : 'info');
    setResults(null);
  };
  return (
    <Modal title={replace ? 'Find and replace' : 'Find'} onClose={onClose} width={520}
      footer={<>
        <Btn onClick={() => { const l = search(); if (!l.length) useStore.getState().toast(`Couldn't find "${find}".`, 'info'); }} disabled={!find}>Find all</Btn>
        <Btn onClick={next} disabled={!find}>Find next</Btn>
        {replace && <Btn variant="primary" onClick={replaceAll} disabled={!find}>Replace all</Btn>}
      </>}>
      <div className="space-y-3">
        <Field label="Find what"><TextInput autoFocus value={find} onChange={e => { setFind(e.target.value); setResults(null); setIdx(-1); }} onKeyDown={e => { if (e.key === 'Enter') next(); }} /></Field>
        {replace && <Field label="Replace with"><TextInput value={rep} onChange={e => setRep(e.target.value)} /></Field>}
        <div className="flex flex-wrap gap-4">
          <Checkbox checked={matchCase} onChange={b => { setMatchCase(b); setResults(null); }} label="Match case" />
          <Checkbox checked={whole} onChange={b => { setWhole(b); setResults(null); }} label="Match entire cell" />
          <Checkbox checked={allSheets} onChange={b => { setAllSheets(b); setResults(null); }} label="All sheets" />
        </div>
        {results && (
          <div className="max-h-56 overflow-auto rounded border border-slate-200 text-sm">
            <div className="sticky top-0 bg-slate-50 px-2 py-1 text-xs text-slate-500">{results.length} cell{results.length === 1 ? '' : 's'} found</div>
            {results.slice(0, 500).map((h, i) => (
              <button type="button" key={i} onClick={() => goTo(i)} className={cx('grid w-full grid-cols-[90px_60px_1fr] gap-2 px-2 py-1 text-left', i === idx ? 'bg-blue-50' : 'hover:bg-slate-50')}>
                <span className="truncate text-slate-500">{h.sheet}</span><span className="font-mono text-slate-600">{colToLetters(h.c)}{h.r + 1}</span><span className="truncate">{h.text}</span>
              </button>
            ))}
          </div>
        )}
      </div>
    </Modal>
  );
}

// ── Sort ─────────────────────────────────────────────────────────────────

function SortDialog({ onClose, payload }: { onClose: () => void; payload?: { asc?: boolean; quick?: boolean } }) {
  const { sheet, range: sel } = useActive();
  const init = useMemo(() => dataRegion(), []);
  const [hasHeader, setHasHeader] = useState(init.hasHeader);
  const [keys, setKeys] = useState<{ col: number; asc: boolean }[]>([{ col: Math.max(init.range.c1, Math.min(sel.c1, init.range.c2)), asc: payload?.asc ?? true }]);
  const colName = (c: number) => (hasHeader ? `${String(getRaw(sheet, init.range.r1, c) ?? '')} (${colToLetters(c)})` : `Column ${colToLetters(c)}`);
  const run = (k = keys) => { useStore.getState().sort(init.range, k, hasHeader); onClose(); };
  if (payload?.quick) { queueMicrotask(() => run()); return null; }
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

function CondFormatDialog({ onClose, initialOp }: { onClose: () => void; initialOp?: CondOp }) {
  const { range } = useActive();
  const [kind, setKind] = useState<'rule' | 'scale' | 'bar'>('rule');
  const [rangeText, setRangeText] = useState(rangeToA1({ ...range, r2: Math.min(range.r2, useStore.getState().wb.sheets.find(s => s.id === useStore.getState().activeSheetId)!.rows.length - 1) }));
  const [op, setOp] = useState<CondOp>(initialOp ?? 'gt');
  const [v1, setV1] = useState('');
  const [v2, setV2] = useState('');
  const [styleIdx, setStyleIdx] = useState(0);
  const [scaleIdx, setScaleIdx] = useState(0);
  const [barColor, setBarColor] = useState('#638ec6');
  const needsValue = !['blank', 'notBlank', 'duplicate', 'unique', 'aboveAvg', 'belowAvg'].includes(op);
  const ok = () => {
    const rg = parseRange(rangeText);
    if (!rg) { useStore.getState().toast('Enter a valid range like B2:B100.', 'error'); return; }
    const s = useStore.getState();
    if (kind === 'rule') s.addCondFormat({ kind: 'rule', range: rg, op, value: op === 'top10' ? v1 || '10' : v1, value2: v2, style: HIGHLIGHT_STYLES[styleIdx].style });
    else if (kind === 'scale') { const p = SCALE_PRESETS[scaleIdx]; s.addCondFormat({ kind: 'scale', range: rg, min: p.min, mid: p.mid, max: p.max }); }
    else s.addCondFormat({ kind: 'bar', range: rg, color: barColor });
    onClose();
  };
  return (
    <Modal title="New formatting rule" onClose={onClose} width={500} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={ok}>OK</Btn></>}>
      <div className="space-y-3">
        <Field label="Apply to"><TextInput value={rangeText} onChange={e => setRangeText(e.target.value)} className="font-mono" /></Field>
        <Field label="Rule type"><Select value={kind} onChange={v => setKind(v as 'rule')} options={[{ value: 'rule', label: 'Format cells that…' }, { value: 'scale', label: 'Colour scale' }, { value: 'bar', label: 'Data bars' }]} /></Field>
        {kind === 'rule' && (
          <>
            <div className="flex gap-2">
              <Select value={op} onChange={v => setOp(v as CondOp)} options={RULE_OPS.map(o => ({ value: o, label: COND_LABEL[o] }))} />
              {needsValue && <TextInput autoFocus placeholder={op === 'top10' ? '10' : 'value'} value={v1} onChange={e => setV1(e.target.value)} />}
              {op === 'between' && <TextInput placeholder="and" value={v2} onChange={e => setV2(e.target.value)} />}
            </div>
            <Field group label="Format with">
              <div className="grid grid-cols-1 gap-1">
                {HIGHLIGHT_STYLES.map((h, i) => (
                  <button type="button" key={i} onClick={() => setStyleIdx(i)} className={cx('rounded border px-3 py-1.5 text-left text-sm', i === styleIdx ? 'border-blue-500 ring-2 ring-blue-500/20' : 'border-slate-200')} style={{ background: h.style.bg, color: h.style.fc, fontWeight: h.style.b ? 700 : undefined }}>{h.label}</button>
                ))}
              </div>
            </Field>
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
    if (ed.active) { const t = ed.text.slice(0, ed.caret) + sel + '(' + ed.text.slice(ed.caret); ed.setText(t, ed.caret + sel.length + 1); }
    else ed.start(s.activeSheetId, a.r1, a.c1, `=${sel}(`, 'edit');
    onClose();
  };
  return (
    <Modal title="Insert function" onClose={onClose} width={620} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={insert}>Insert</Btn></>}>
      <div className="mb-3 flex gap-2">
        <TextInput autoFocus placeholder="Name or plain words, e.g. 'lookup' or 'percent of total'" value={q} onChange={e => setQ(e.target.value)} />
        <Select className="w-44" value={cat} onChange={setCat} options={['Most used', ...FUNCTION_CATEGORIES, 'All'].map(c => ({ value: c, label: c }))} />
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
  const { sheet, range } = useActive();
  const [setCell, setSetCell] = useState(`${colToLetters(range.c1)}${range.r1 + 1}`);
  const [target, setTarget] = useState('');
  const [changing, setChanging] = useState('');
  const [status, setStatus] = useState<string | null>(null);
  const run = () => {
    const s = useStore.getState();
    const a = parseA1(setCell), b = parseA1(changing), goal = Number(target);
    if (!a || !b || isNaN(goal)) { setStatus('Enter a formula cell, a numeric target and an input cell.'); return; }
    if (!isFormula(getRaw(sheet, a.r, a.c))) { setStatus(`${setCell} must contain a formula.`); return; }
    if (isFormula(getRaw(sheet, b.r, b.c))) { setStatus(`${changing} must be a value, not a formula.`); return; }
    const base = s.wb;
    const evalAt = (x: number): number => {
      const wb = { ...base, sheets: base.sheets.map(sh => (sh.id === sheet.id ? setCells(sh, [{ r: b.r, c: b.c, v: x }]) : sh)) };
      s.engine.update(wb);
      const v: Value = s.engine.getValue(sheet.id, a.r, a.c);
      return typeof v === 'number' ? v - goal : NaN;
    };
    const start = getRaw(sheet, b.r, b.c);
    let x0 = typeof start === 'number' ? start : 0;
    let x1 = x0 === 0 ? 1 : x0 * 1.1;
    let f0 = evalAt(x0), f1 = evalAt(x1);
    let found: number | null = null;
    for (let i = 0; i < 100 && !isNaN(f0) && !isNaN(f1); i++) {
      if (Math.abs(f1) < 1e-9 * Math.max(1, Math.abs(goal))) { found = x1; break; }
      if (f1 === f0) { x1 += 1e-6 * Math.max(1, Math.abs(x1)); f1 = evalAt(x1); continue; }
      const x2 = x1 - (f1 * (x1 - x0)) / (f1 - f0);
      x0 = x1; f0 = f1; x1 = x2; f1 = evalAt(x1);
    }
    s.engine.update(base);
    if (found === null && Math.abs(f1) < 1e-6 * Math.max(1, Math.abs(goal))) found = x1;
    if (found === null || !isFinite(found)) { setStatus('Goal Seek could not find a solution.'); return; }
    const sol = parseFloat(found.toPrecision(12));
    s.setRangeRaw(sheet.id, b.r, b.c, [[sol]], 'Goal seek');
    setStatus(`Found a solution: ${changing} = ${sol}`);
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
  const create = () => {
    const rg = parseRange(text);
    if (!rg) { useStore.getState().toast('Enter a valid range like A1:F200.', 'error'); return; }
    const t = useStore.getState().createTable(sheet.id, normRange(rg), name || undefined);
    if (t) { useStore.getState().toast(`Created table ${t.name}. Use it in formulas as ${t.name}[Column], in pivots and in reports.`, 'success'); onClose(); }
  };
  return (
    <Modal title="Create table" onClose={onClose} width={440} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={create}>Create</Btn></>}>
      <div className="space-y-3">
        <p className="text-sm text-slate-600">Tables give your data a name and typed columns. They grow automatically when you add rows, and they feed pivots and reports.</p>
        <Field label="Range (first row = headers)"><TextInput value={text} onChange={e => setText(e.target.value)} className="font-mono" /></Field>
        <Field label="Table name (optional)"><TextInput value={name} onChange={e => setName(e.target.value)} placeholder={sheet.name.replace(/[^A-Za-z0-9_]/g, '_')} /></Field>
      </div>
    </Modal>
  );
}

function GoToDialog({ onClose }: { onClose: () => void }) {
  const [text, setText] = useState('');
  const tables = useStore(s => s.wb.tables);
  const go = (ref: string) => {
    const s = useStore.getState();
    const t = tables.find(x => x.name.toLowerCase() === ref.toLowerCase());
    if (t) { s.setActiveSheet(t.sheetId); s.select(t.sheetId, { r: t.headerRow, c: t.c1 }, { r: t.endRow, c: t.c2 }); onClose(); return; }
    const bang = ref.lastIndexOf('!');
    let sid = s.activeSheetId;
    if (bang > 0) { const sh = s.wb.sheets.find(x => x.name.toLowerCase() === ref.slice(0, bang).replace(/^'|'$/g, '').toLowerCase()); if (!sh) { s.toast('Unknown sheet.', 'error'); return; } sid = sh.id; s.setActiveSheet(sid); }
    const rg = parseRange(bang > 0 ? ref.slice(bang + 1) : ref);
    if (!rg) { s.toast('Enter a reference like B12, A1:D20 or a table name.', 'error'); return; }
    s.growSheet(sid, rg.r1 + 50, rg.c1 + 5);
    s.select(sid, { r: rg.r1, c: rg.c1 }, { r: Math.min(rg.r2, rg.r1 + 100000), c: rg.c2 });
    onClose();
  };
  return (
    <Modal title="Go to" onClose={onClose} width={380} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={() => go(text)}>Go</Btn></>}>
      <Field label="Reference"><TextInput autoFocus value={text} onChange={e => setText(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') go(text); }} placeholder="e.g. B12, Sheet2!A1:D20, Sales" /></Field>
      {tables.length > 0 && <div className="mt-3 flex flex-wrap gap-1">{tables.map(t => <button type="button" key={t.id} onClick={() => go(t.name)} className="rounded bg-slate-100 px-2 py-1 text-xs hover:bg-slate-200">{t.name}</button>)}</div>}
    </Modal>
  );
}

export const SHORTCUTS: [string, string][] = [
  ['Arrow keys', 'Move; with Shift to extend the selection'], ['Ctrl + Arrow', 'Jump to the edge of the data (Shift extends)'], ['Home / Ctrl + Home / Ctrl + End', 'Row start / A1 / last used cell'],
  ['Page Up / Down', 'Move one screen'], ['Ctrl + Page Up / Down', 'Previous / next sheet'], ['Enter / Tab', 'Commit and move down / right'],
  ['F2', 'Edit the active cell'], ['F4 (editing)', 'Toggle $ absolute references'], ['F4', 'Repeat last action'], ['Esc', 'Cancel editing'],
  ['Alt + Enter', 'New line in a cell'], ['Ctrl + Enter', 'Fill the whole selection with the entry'], ['Ctrl + D / R', 'Fill down / right'],
  ['Ctrl + E', 'Flash Fill'], ["Ctrl + '", 'Copy the formula from the cell above'], ['Ctrl + Shift + "', 'Copy the value from the cell above'],
  ['Ctrl + ; / Ctrl + Shift + :', "Insert today's date / current time"], ['Alt + =', 'AutoSum'], ['Alt + Down', 'Open a validation dropdown'],
  ['Ctrl + C / X / V', 'Copy / cut / paste'], ['Ctrl + Z / Y', 'Undo / redo'], ['Delete', 'Clear contents'],
  ['Ctrl + B / I / U / 5', 'Bold / italic / underline / strikethrough'], ['Ctrl + 1', 'Format cells'],
  ['Ctrl + Shift + $ % # @ ! ~ ^', 'Currency / percent / date / time / number / general / scientific'], ['Ctrl + Shift + & / _', 'Outline border / remove borders'],
  ['Ctrl + 9 / 0', 'Hide rows / columns'], ['Ctrl + Shift + ( / )', 'Unhide rows / columns'], ['Ctrl + + / -', 'Insert / delete selected rows or columns'],
  ['Ctrl + Space / Shift + Space', 'Select column / row'], ['Ctrl + A / Ctrl + Shift + *', 'Select all / current region'],
  ['Ctrl + F / H / G', 'Find / replace / go to'], ['Ctrl + K', 'Insert link'], ['Shift + F2', 'Add or edit a note'],
  ['Ctrl + T', 'Create table'], ['Ctrl + Shift + L', 'Toggle filter'], ['Ctrl + [ / ]', 'Trace precedents / dependents'],
  ['Ctrl + `', 'Show formulas'], ['F9', 'Recalculate'], ['Shift + F11', 'New sheet'], ['Alt + F1', 'Insert a chart of the selection'], ['F11', 'Chart on a new sheet'], ['Tab … Enter', 'Type across a row, then return to its first column'], ['Ctrl + Backspace', 'Scroll to the active cell'],
  ['Ctrl + S / O / P', 'Save / open / print'], ['Your own', 'Assign any Ctrl/Alt shortcut to a macro (Developer > Macros)'],
];

function ShortcutsDialog({ onClose }: { onClose: () => void }) {
  return (
    <Modal title="Keyboard shortcuts" onClose={onClose} width={560}>
      <div className="grid grid-cols-[200px_1fr] gap-x-4 gap-y-1.5 text-sm">
        {SHORTCUTS.map(([k, d]) => (
          <Fragment key={k}><kbd className="rounded border border-slate-300 bg-slate-50 px-2 py-0.5 text-center font-mono text-xs text-slate-700">{k}</kbd><span className="text-slate-600">{d}</span></Fragment>
        ))}
      </div>
    </Modal>
  );
}

export { isError, isDateFormat };
