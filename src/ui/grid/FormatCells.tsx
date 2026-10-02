// Format Cells (Ctrl+1), laid out like Excel's: Number, Alignment, Font,
// Border, Fill and Protection.

import { useState, type ReactNode } from 'react';
import { useStore } from '../../store/store';
import { Modal, Btn, TextInput, Select, Field, Checkbox, cx, PALETTE } from '../common';
import { FORMAT_PRESETS, formatValue } from '../../engine/format';
import { currencyFormat, parseCurrencyFormat, defaultCurrencyCode, currencyByCode } from '../../engine/currency';
import { CurrencySelect } from './CurrencyPicker';
import { getStyle } from '../../engine/workbook';
import { cellKey } from '../../engine/address';
import type { CellStyle, HAlign, VAlign, LineStyle, FillPattern, Range, Sheet } from '../../engine/types';
import { LINE_STYLES, PATTERNS, borderCss, fillCss, patternCss, gradientCss, textDecoCss } from './cellCss';

type Tab = 'Number' | 'Alignment' | 'Font' | 'Border' | 'Fill' | 'Protection';

export const FONT_LIST = [
  'Inter', 'Aptos', 'Aptos Narrow', 'Arial', 'Arial Black', 'Arial Narrow', 'Book Antiqua', 'Bookman Old Style', 'Calibri', 'Calibri Light', 'Cambria', 'Candara',
  'Century Gothic', 'Comic Sans MS', 'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Franklin Gothic Medium', 'Garamond', 'Georgia', 'Gill Sans MT', 'Impact',
  'Lucida Console', 'Lucida Sans Unicode', 'Palatino Linotype', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana',
];
export const SIZE_LIST = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

type Edge = 't' | 'b' | 'l' | 'r' | 'h' | 'v' | 'up' | 'down';
type Line = { color: string; style: LineStyle } | null;

function Swatches({ value, onPick, none }: { value?: string; onPick: (c: string | undefined) => void; none?: string }) {
  return (
    <div>
      {none && <button type="button" onClick={() => onPick(undefined)} className={cx('mb-1.5 w-full rounded border px-2 py-1 text-left text-xs', !value ? 'border-blue-600 bg-blue-50' : 'border-slate-200 hover:bg-slate-50')}>{none}</button>}
      <div className="grid grid-cols-10 gap-1">
        {PALETTE.map(c => <button type="button" key={c} title={c} aria-label={c} onClick={() => onPick(c)} className={cx('h-4 w-4 rounded-sm border', value?.toLowerCase() === c ? 'border-blue-600 ring-2 ring-blue-500/40' : 'border-slate-200')} style={{ background: c }} />)}
      </div>
      <label className="mt-1.5 flex items-center gap-2 text-xs text-slate-600">More colours <input type="color" value={value ?? '#000000'} className="h-6 w-10 cursor-pointer" onChange={e => onPick(e.target.value)} /></label>
    </div>
  );
}

function ListBox({ items, value, onPick, render, label, className }: { items: string[]; value: string; onPick: (v: string) => void; render?: (v: string) => ReactNode; label: string; className?: string }) {
  return (
    <div role="listbox" aria-label={label} className={cx('overflow-y-auto rounded border border-slate-300 bg-white', className)}>
      {items.map(it => (
        <button type="button" role="option" aria-selected={it === value} key={it} onClick={() => onPick(it)}
          className={cx('block w-full truncate px-2 py-0.5 text-left text-xs', it === value ? 'bg-blue-600 text-white' : 'hover:bg-slate-100')}>{render ? render(it) : it}</button>
      ))}
    </div>
  );
}

/** Excel's orientation dial: drag or click to set the text angle. */
function AngleDial({ value, onChange, disabled }: { value: number; onChange: (deg: number) => void; disabled?: boolean }) {
  const set = (e: React.PointerEvent<SVGSVGElement>) => {
    if (disabled) return;
    const box = e.currentTarget.getBoundingClientRect();
    const x = e.clientX - box.left - 12, y = e.clientY - box.top - box.height / 2;
    const deg = Math.round((Math.atan2(-y, Math.max(0, x)) * 180) / Math.PI);
    onChange(Math.max(-90, Math.min(90, deg)));
  };
  const a = (value * Math.PI) / 180;
  return (
    <svg viewBox="0 0 110 120" className={cx('h-28 w-24 touch-none select-none', disabled ? 'opacity-40' : 'cursor-pointer')} role="slider" aria-label="Text angle" aria-valuemin={-90} aria-valuemax={90} aria-valuenow={value}
      onPointerDown={e => { e.currentTarget.setPointerCapture(e.pointerId); set(e); }} onPointerMove={e => { if (e.buttons) set(e); }}>
      <path d="M12 12 A48 48 0 0 1 12 108" fill="none" stroke="#cbd5e1" strokeWidth={1.5} transform="translate(0 0)" />
      {[-90, -45, 0, 45, 90].map(d => { const r = (d * Math.PI) / 180; return <circle key={d} cx={12 + 48 * Math.cos(r)} cy={60 - 48 * Math.sin(r)} r={2.2} fill="#94a3b8" />; })}
      <line x1={12} y1={60} x2={12 + 44 * Math.cos(a)} y2={60 - 44 * Math.sin(a)} stroke="#dc2626" strokeWidth={2} />
      <text x={12 + 18 * Math.cos(a)} y={60 - 18 * Math.sin(a)} fontSize={10} fill="#0f172a" transform={`rotate(${-value} ${12 + 18 * Math.cos(a)} ${60 - 18 * Math.sin(a)})`} dominantBaseline="middle">Text</text>
      <circle cx={12 + 48 * Math.cos(a)} cy={60 - 48 * Math.sin(a)} r={4} fill="#dc2626" />
    </svg>
  );
}

export function FormatCellsDialog({ onClose, initialTab }: { onClose: () => void; initialTab?: Tab }) {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
  const range = useStore.getState().selectedRange(sheet.id);
  const cur = getStyle(sheet, range.r1, range.c1) ?? {};
  const [tab, setTab] = useState<Tab>(initialTab ?? 'Number');
  const [st, setSt] = useState<CellStyle>({ ...cur });
  const patch = (p: Partial<CellStyle>) => setSt(prev => ({ ...prev, ...p }));
  const multi = range.r1 !== range.r2 || range.c1 !== range.c2;
  const isMerged = sheet.merges.some(m => m.r1 === range.r1 && m.c1 === range.c1 && m.r2 === range.r2 && m.c2 === range.c2);
  const [merge, setMerge] = useState(isMerged);
  const locked0 = !sheet.unlocked?.[cellKey(range.r1, range.c1)];
  const [locked, setLocked] = useState(locked0);

  // borders: what each edge of the selection should become (undefined = leave as it is)
  const lastR = getStyle(sheet, range.r2, range.c2) ?? {};
  const init = (c?: string, s?: LineStyle): Line => (c ? { color: c, style: s ?? 'thin' } : null);
  const [edges, setEdges] = useState<Partial<Record<Edge, Line>>>({});
  const shown: Record<Edge, Line> = {
    t: edges.t !== undefined ? edges.t : init(cur.bd?.t, cur.bds?.t),
    l: edges.l !== undefined ? edges.l : init(cur.bd?.l, cur.bds?.l),
    b: edges.b !== undefined ? edges.b : init(lastR.bd?.b, lastR.bds?.b),
    r: edges.r !== undefined ? edges.r : init(lastR.bd?.r, lastR.bds?.r),
    h: edges.h !== undefined ? edges.h : null,
    v: edges.v !== undefined ? edges.v : null,
    up: edges.up !== undefined ? edges.up : init(cur.dg?.up, cur.dg?.style),
    down: edges.down !== undefined ? edges.down : init(cur.dg?.down, cur.dg?.style),
  };
  const [lineStyle, setLineStyle] = useState<LineStyle>('thin');
  const [lineColor, setLineColor] = useState('#000000');
  const pen = { color: lineColor, style: lineStyle };
  const toggleEdge = (e: Edge) => setEdges(x => ({ ...x, [e]: shown[e] && shown[e]!.color === pen.color && shown[e]!.style === pen.style ? null : pen }));

  const apply = () => {
    const s = useStore.getState();
    const out: Partial<CellStyle> = { ...st };
    for (const k of ['b', 'i', 'u', 'u2', 's', 'sup', 'sub', 'fc', 'bg', 'fs', 'ff', 'ha', 'va', 'wrap', 'shrink', 'rot', 'vert', 'nf', 'indent', 'pat', 'pc', 'grad', 'hideFx'] as (keyof CellStyle)[]) if (!(k in st) || st[k] === false) (out as Record<string, unknown>)[k] = undefined;
    delete out.bd; delete out.bds; delete out.dg;
    if (out.nf === 'General') out.nf = undefined;
    if (!out.rot) out.rot = undefined;
    s.styleRange(sheet.id, range, out);
    if (Object.keys(edges).length) s.updateSheet(sheet.id, sh => applyBorders(sh, range, edges), 'Borders');
    if (multi && merge !== isMerged) { if (merge) s.merge(range, 'merge'); else s.unmerge(range); }
    if (locked !== locked0) s.setUnlocked(sheet.id, range, !locked);
    onClose();
  };

  const sample = useStore.getState().engine.getValue(sheet.id, range.r1, range.c1);
  const preview = formatValue(typeof sample === 'number' ? sample : 1234.5678, st.nf).text;
  const previewNeg = formatValue(-(typeof sample === 'number' ? Math.abs(sample) : 1234.5678), st.nf);
  const curFmt = parseCurrencyFormat(st.nf);
  const defCode = defaultCurrencyCode(useStore.getState().wb.settings);
  const fontStyle = st.b && st.i ? 'Bold Italic' : st.b ? 'Bold' : st.i ? 'Italic' : 'Regular';
  const [fontQuery, setFontQuery] = useState(st.ff ?? 'Inter');
  const fonts = FONT_LIST.includes(st.ff ?? 'Inter') ? FONT_LIST : [st.ff!, ...FONT_LIST];
  const tabs: Tab[] = ['Number', 'Alignment', 'Font', 'Border', 'Fill', 'Protection'];

  return (
    <Modal title="Format cells" onClose={onClose} width={640} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={apply}>OK</Btn></>}>
      <div className="mb-4 flex gap-1 overflow-x-auto border-b border-slate-200" role="tablist">
        {tabs.map(t => (
          <button type="button" role="tab" aria-selected={tab === t} key={t} onClick={() => setTab(t)} className={cx('-mb-px shrink-0 border-b-2 px-3 py-1.5 text-sm', tab === t ? 'border-blue-600 font-medium text-blue-700' : 'border-transparent text-slate-600 hover:text-slate-900')}>{t}</button>
        ))}
      </div>

      {tab === 'Number' && (
        <div className="grid gap-4 sm:grid-cols-[180px_1fr]">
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
            <Field label="Format code" hint={<>Excel format codes, e.g. <code>#,##0.00</code>, <code>"₹"#,##,##0</code>, <code>dd-mm-yyyy</code>, <code>0.0%</code>, <code>#,##0;[Red]-#,##0</code></>}>
              <TextInput value={st.nf ?? 'General'} onChange={e => patch({ nf: e.target.value })} className="font-mono" />
            </Field>
          </div>
        </div>
      )}

      {tab === 'Alignment' && (
        <div className="grid gap-4 sm:grid-cols-[1fr_9rem]">
          <div className="space-y-3">
            <div className="text-xs font-semibold text-slate-600">Text alignment</div>
            <div className="grid grid-cols-[1fr_6rem] gap-2">
              <Field label="Horizontal"><Select value={st.ha ?? ''} onChange={v => patch({ ha: (v || undefined) as HAlign | undefined })} options={[
                { value: '', label: 'General' }, { value: 'left', label: 'Left (Indent)' }, { value: 'center', label: 'Center' }, { value: 'right', label: 'Right (Indent)' },
                { value: 'fill', label: 'Fill' }, { value: 'justify', label: 'Justify' }, { value: 'centerAcross', label: 'Center Across Selection' }, { value: 'distributed', label: 'Distributed (Indent)' },
              ]} /></Field>
              <Field label="Indent"><TextInput type="number" min={0} max={15} value={st.indent ?? 0} onChange={e => patch({ indent: +e.target.value || undefined })} /></Field>
            </div>
            <Field label="Vertical"><Select value={st.va ?? ''} onChange={v => patch({ va: (v || undefined) as VAlign | undefined })} options={[{ value: 'top', label: 'Top' }, { value: 'middle', label: 'Center' }, { value: '', label: 'Bottom' }]} /></Field>
            <div className="text-xs font-semibold text-slate-600">Text control</div>
            <div className="flex flex-col gap-1.5">
              <Checkbox checked={!!st.wrap} onChange={b => patch({ wrap: b || undefined, ...(b ? { shrink: undefined } : {}) })} label="Wrap text" />
              <Checkbox checked={!!st.shrink} onChange={b => patch({ shrink: b || undefined, ...(b ? { wrap: undefined } : {}) })} label="Shrink to fit" />
              {multi && <Checkbox checked={merge} onChange={setMerge} label="Merge cells" />}
            </div>
          </div>
          <div className="space-y-2">
            <div className="text-xs font-semibold text-slate-600">Orientation</div>
            <div className="flex items-start gap-2">
              <button type="button" title="Vertical text" aria-pressed={!!st.vert} onClick={() => patch({ vert: !st.vert || undefined, rot: undefined })}
                className={cx('flex h-28 w-7 flex-col items-center justify-center rounded border text-[10px] font-semibold leading-3', st.vert ? 'border-blue-600 bg-blue-50 text-blue-800' : 'border-slate-300 text-slate-600 hover:bg-slate-50')}>
                {'Text'.split('').map((ch, i) => <span key={i}>{ch}</span>)}
              </button>
              <AngleDial value={st.rot ?? 0} disabled={st.vert} onChange={d => patch({ rot: d || undefined, vert: undefined })} />
            </div>
            <div className="flex items-center gap-1.5 text-xs text-slate-600">
              <TextInput type="number" min={-90} max={90} value={st.rot ?? 0} disabled={st.vert} onChange={e => patch({ rot: Math.max(-90, Math.min(90, +e.target.value || 0)) || undefined })} className="!w-16" /> degrees
            </div>
          </div>
        </div>
      )}

      {tab === 'Font' && (
        <div className="space-y-3">
          <div className="grid gap-3 sm:grid-cols-[1fr_8rem_5rem]">
            <Field label="Font">
              <TextInput value={fontQuery} onChange={e => { setFontQuery(e.target.value); const hit = FONT_LIST.find(f => f.toLowerCase() === e.target.value.trim().toLowerCase()); patch({ ff: hit && hit !== 'Inter' ? hit : e.target.value.trim() && e.target.value.trim() !== 'Inter' ? e.target.value.trim() : undefined }); }} />
              <ListBox label="Fonts" className="mt-1 h-36" items={fonts} value={st.ff ?? 'Inter'} onPick={f => { setFontQuery(f); patch({ ff: f === 'Inter' ? undefined : f }); }} render={f => <span style={{ fontFamily: f }}>{f}</span>} />
            </Field>
            <Field label="Font style">
              <TextInput value={fontStyle} readOnly />
              <ListBox label="Font styles" className="mt-1 h-36" items={['Regular', 'Italic', 'Bold', 'Bold Italic']} value={fontStyle} onPick={v => patch({ b: v.includes('Bold') || undefined, i: v.includes('Italic') || undefined })}
                render={v => <span style={{ fontWeight: v.includes('Bold') ? 700 : 400, fontStyle: v.includes('Italic') ? 'italic' : undefined }}>{v}</span>} />
            </Field>
            <Field label="Size">
              <TextInput type="number" min={1} max={409} value={st.fs ?? 11} onChange={e => patch({ fs: +e.target.value && +e.target.value !== 11 ? +e.target.value : undefined })} />
              <ListBox label="Sizes" className="mt-1 h-36" items={SIZE_LIST.map(String)} value={String(st.fs ?? 11)} onPick={v => patch({ fs: +v === 11 ? undefined : +v })} />
            </Field>
          </div>
          <div className="grid gap-3 sm:grid-cols-2">
            <Field label="Underline"><Select value={st.u2 ? 'double' : st.u ? 'single' : 'none'} onChange={v => patch({ u: v === 'single' || undefined, u2: v === 'double' || undefined })} options={[{ value: 'none', label: 'None' }, { value: 'single', label: 'Single' }, { value: 'double', label: 'Double' }]} /></Field>
            <div className="flex items-end pb-1"><Checkbox checked={!st.ff && !st.fs && !st.b && !st.i && !st.u && !st.u2 && !st.s && !st.fc && !st.sup && !st.sub} onChange={b => { if (b) { setFontQuery('Inter'); patch({ ff: undefined, fs: undefined, b: undefined, i: undefined, u: undefined, u2: undefined, s: undefined, fc: undefined, sup: undefined, sub: undefined }); } }} label="Normal font" /></div>
          </div>
          <div className="grid gap-3 sm:grid-cols-2">
            <Field group label="Effects">
              <div className="flex flex-col gap-1.5 rounded border border-slate-200 p-2">
                <Checkbox checked={!!st.s} onChange={b => patch({ s: b || undefined })} label="Strikethrough" />
                <Checkbox checked={!!st.sup} onChange={b => patch({ sup: b || undefined, ...(b ? { sub: undefined } : {}) })} label="Superscript" />
                <Checkbox checked={!!st.sub} onChange={b => patch({ sub: b || undefined, ...(b ? { sup: undefined } : {}) })} label="Subscript" />
              </div>
            </Field>
            <Field group label="Colour"><Swatches value={st.fc} onPick={c => patch({ fc: c })} none="Automatic" /></Field>
          </div>
          <Field group label="Preview">
            <div className="flex h-16 items-center justify-center overflow-hidden rounded border border-slate-200 bg-white">
              <span style={{ color: st.fc, fontWeight: st.b ? 700 : 400, fontStyle: st.i ? 'italic' : undefined, ...textDecoCss(st), fontFamily: st.ff, fontSize: Math.min(40, (st.fs ?? 11) * 1.25) }}>
                {st.sup || st.sub ? <>Aa<span style={{ fontSize: '0.7em', position: 'relative', top: st.sup ? '-0.5em' : '0.3em' }}>Bb</span></> : (st.ff ?? 'Inter')}
              </span>
            </div>
          </Field>
        </div>
      )}

      {tab === 'Border' && (
        <div className="grid gap-4 sm:grid-cols-[10rem_1fr]">
          <div className="space-y-3">
            <Field group label="Line style">
              <div role="listbox" aria-label="Line style" className="grid grid-cols-1 gap-0.5 rounded border border-slate-300 p-1">
                {LINE_STYLES.map(l => (
                  <button type="button" role="option" aria-selected={lineStyle === l.style} key={l.style} title={l.label} onClick={() => setLineStyle(l.style)}
                    className={cx('flex h-6 items-center rounded px-2', lineStyle === l.style ? 'bg-blue-100 ring-1 ring-blue-500' : 'hover:bg-slate-100')}>
                    <span className="block w-full" style={{ borderTop: borderCss('#0f172a', l.style) }} />
                  </button>
                ))}
              </div>
            </Field>
            <Field group label="Colour"><Swatches value={lineColor} onPick={c => setLineColor(c ?? '#000000')} /></Field>
          </div>
          <div className="space-y-3">
            <Field group label="Presets">
              <div className="flex gap-2">
                <Btn size="sm" onClick={() => setEdges({ t: null, b: null, l: null, r: null, h: null, v: null, up: null, down: null })}>None</Btn>
                <Btn size="sm" onClick={() => setEdges(x => ({ ...x, t: pen, b: pen, l: pen, r: pen }))}>Outline</Btn>
                <Btn size="sm" disabled={!multi} onClick={() => setEdges(x => ({ ...x, h: range.r2 > range.r1 ? pen : x.h, v: range.c2 > range.c1 ? pen : x.v }))}>Inside</Btn>
              </div>
            </Field>
            <Field group label="Border (click a side, or the buttons, to add or remove it)">
              <div className="flex items-start gap-3">
                <div className="flex flex-col gap-1">
                  {(['t', 'h', 'b', 'up'] as Edge[]).map(e => <EdgeBtn key={e} edge={e} on={!!shown[e]} disabled={(e === 'h' && range.r1 === range.r2)} onClick={() => toggleEdge(e)} />)}
                </div>
                <div className="relative h-32 w-44 bg-white" aria-label="Border preview">
                  <svg className="absolute inset-0 h-full w-full" viewBox="0 0 176 128" preserveAspectRatio="none">
                    {shown.up && <line x1={8} y1={120} x2={168} y2={8} stroke={shown.up.color} strokeWidth={shown.up.style === 'thick' ? 3 : shown.up.style === 'medium' ? 2 : 1} />}
                    {shown.down && <line x1={8} y1={8} x2={168} y2={120} stroke={shown.down.color} strokeWidth={shown.down.style === 'thick' ? 3 : shown.down.style === 'medium' ? 2 : 1} />}
                  </svg>
                  <div className="absolute inset-2 grid text-[11px] text-slate-500" style={{ gridTemplateColumns: multi && range.c2 > range.c1 ? '1fr 1fr' : '1fr', gridTemplateRows: multi && range.r2 > range.r1 ? '1fr 1fr' : '1fr',
                    borderTop: shown.t ? borderCss(shown.t.color, shown.t.style) : '1px dashed #cbd5e1', borderBottom: shown.b ? borderCss(shown.b.color, shown.b.style) : '1px dashed #cbd5e1',
                    borderLeft: shown.l ? borderCss(shown.l.color, shown.l.style) : '1px dashed #cbd5e1', borderRight: shown.r ? borderCss(shown.r.color, shown.r.style) : '1px dashed #cbd5e1' }}>
                    {Array.from({ length: (range.c2 > range.c1 ? 2 : 1) * (range.r2 > range.r1 ? 2 : 1) }, (_, i) => {
                      const cols = range.c2 > range.c1 ? 2 : 1, rr = Math.floor(i / cols), cc = i % cols;
                      return <div key={i} className="flex items-center justify-center" style={{ borderBottom: rr === 0 && range.r2 > range.r1 ? (shown.h ? borderCss(shown.h.color, shown.h.style) : '1px dashed #e2e8f0') : undefined, borderRight: cc === 0 && cols > 1 ? (shown.v ? borderCss(shown.v.color, shown.v.style) : '1px dashed #e2e8f0') : undefined }}>Text</div>;
                    })}
                  </div>
                  <button type="button" aria-label="Top border" className="absolute inset-x-2 top-0 h-3" onClick={() => toggleEdge('t')} />
                  <button type="button" aria-label="Bottom border" className="absolute inset-x-2 bottom-0 h-3" onClick={() => toggleEdge('b')} />
                  <button type="button" aria-label="Left border" className="absolute inset-y-2 left-0 w-3" onClick={() => toggleEdge('l')} />
                  <button type="button" aria-label="Right border" className="absolute inset-y-2 right-0 w-3" onClick={() => toggleEdge('r')} />
                </div>
              </div>
              <div className="mt-1 flex gap-1 pl-[2.25rem]">
                {(['l', 'v', 'r', 'down'] as Edge[]).map(e => <EdgeBtn key={e} edge={e} on={!!shown[e]} disabled={(e === 'v' && range.c1 === range.c2)} onClick={() => toggleEdge(e)} />)}
              </div>
            </Field>
            <p className="text-xs text-slate-500">Pick a line style and colour first, then click presets, the preview or the buttons.</p>
          </div>
        </div>
      )}

      {tab === 'Fill' && (
        <div className="grid gap-4 sm:grid-cols-2">
          <Field group label="Background colour"><Swatches value={st.bg} onPick={c => patch({ bg: c, grad: undefined })} none="No colour" /></Field>
          <div className="space-y-3">
            <Field label="Pattern colour">
              <Select value={st.pc ?? '#000000'} onChange={v => patch({ pc: v })} options={['#000000', '#434343', '#666666', '#999999', '#ffffff', '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#0000ff', '#9900ff', ...(st.pc && !['#000000'].includes(st.pc) ? [st.pc] : [])].filter((c, i, a) => a.indexOf(c) === i).map(c => ({ value: c, label: c }))} />
            </Field>
            <Field group label="Pattern style">
              <div className="grid grid-cols-6 gap-1">
                <button type="button" title="None" onClick={() => patch({ pat: undefined })} className={cx('h-6 rounded border text-[10px] text-slate-500', !st.pat ? 'border-blue-600 ring-2 ring-blue-500/30' : 'border-slate-300')}>None</button>
                {PATTERNS.map(p => { const css = patternCss(p.pat, '#334155'); return <button type="button" key={p.pat} title={p.label} aria-label={p.label} onClick={() => patch({ pat: p.pat as FillPattern, grad: undefined })} className={cx('h-6 rounded border bg-white', st.pat === p.pat ? 'border-blue-600 ring-2 ring-blue-500/30' : 'border-slate-300')} style={{ backgroundImage: css.backgroundImage, backgroundSize: css.backgroundSize }} />; })}
              </div>
            </Field>
            <Field group label="Fill effects (gradient)">
              <div className="flex flex-wrap items-center gap-2 text-xs text-slate-600">
                <label className="flex items-center gap-1">From <input type="color" value={st.grad?.c1 ?? '#ffffff'} onChange={e => patch({ grad: { c1: e.target.value, c2: st.grad?.c2 ?? '#4472c4', dir: st.grad?.dir ?? 'h' }, pat: undefined })} className="h-6 w-8" /></label>
                <label className="flex items-center gap-1">to <input type="color" value={st.grad?.c2 ?? '#4472c4'} onChange={e => patch({ grad: { c1: st.grad?.c1 ?? '#ffffff', c2: e.target.value, dir: st.grad?.dir ?? 'h' }, pat: undefined })} className="h-6 w-8" /></label>
                <Select aria-label="Gradient direction" className="!w-36" value={st.grad?.dir ?? 'h'} onChange={v => patch({ grad: { c1: st.grad?.c1 ?? '#ffffff', c2: st.grad?.c2 ?? '#4472c4', dir: v as 'h' }, pat: undefined })}
                  options={[{ value: 'h', label: 'Horizontal' }, { value: 'v', label: 'Vertical' }, { value: 'up', label: 'Diagonal up' }, { value: 'down', label: 'Diagonal down' }, { value: 'center', label: 'From centre' }]} />
                {st.grad && <button type="button" className="text-blue-700 hover:underline" onClick={() => patch({ grad: undefined })}>Remove</button>}
              </div>
            </Field>
            <Field group label="Sample"><div className="h-14 rounded border border-slate-200" style={{ backgroundColor: st.bg, ...fillCss(st), ...(st.grad ? { backgroundImage: gradientCss(st.grad) } : {}) }} /></Field>
          </div>
        </div>
      )}

      {tab === 'Protection' && (
        <div className="space-y-3">
          <Checkbox checked={locked} onChange={setLocked} label="Locked" />
          <Checkbox checked={!!st.hideFx} onChange={b => patch({ hideFx: b || undefined })} label="Hidden (the formula does not show in the formula bar)" />
          <p className="text-xs text-slate-500">Locking cells or hiding formulas has no effect until you protect the sheet (Review tab, Protect sheet). {sheet.protected ? 'This sheet is protected now.' : ''}</p>
        </div>
      )}
    </Modal>
  );
}

const EDGE_LABEL: Record<Edge, string> = { t: 'Top', h: 'Inside horizontal', b: 'Bottom', up: 'Diagonal up', l: 'Left', v: 'Inside vertical', r: 'Right', down: 'Diagonal down' };
function EdgeBtn({ edge, on, onClick, disabled }: { edge: Edge; on: boolean; onClick: () => void; disabled?: boolean }) {
  const path: Record<Edge, string> = { t: 'M3 4 H21', h: 'M3 12 H21', b: 'M3 20 H21', up: 'M4 20 L20 4', l: 'M4 3 V21', v: 'M12 3 V21', r: 'M20 3 V21', down: 'M4 4 L20 20' };
  return (
    <button type="button" title={EDGE_LABEL[edge]} aria-label={EDGE_LABEL[edge]} aria-pressed={on} disabled={disabled} onClick={onClick}
      className={cx('flex h-7 w-7 items-center justify-center rounded border disabled:opacity-30', on ? 'border-blue-600 bg-blue-50' : 'border-slate-300 hover:bg-slate-50')}>
      <svg viewBox="0 0 24 24" className="h-5 w-5"><rect x={3} y={3} width={18} height={18} fill="none" stroke="#cbd5e1" strokeDasharray="2 2" /><path d={path[edge]} stroke={on ? '#1d4ed8' : '#475569'} strokeWidth={2} /></svg>
    </button>
  );
}

/** Put each chosen edge on the right cells: outer edges on the outside, inner lines between cells, diagonals on all. */
export function applyBorders(sh: Sheet, rg: Range, edges: Partial<Record<Edge, Line>>): Sheet {
  const styles = { ...sh.styles };
  const r2 = Math.min(rg.r2, rg.r1 + 5000), c2 = Math.min(rg.c2, rg.c1 + 500);
  const set = (st: CellStyle, side: 't' | 'b' | 'l' | 'r', line: Line | undefined) => {
    if (line === undefined) return st;
    const bd = { ...(st.bd ?? {}) }, bds = { ...(st.bds ?? {}) };
    if (line) { bd[side] = line.color; if (line.style === 'thin') delete bds[side]; else bds[side] = line.style; } else { delete bd[side]; delete bds[side]; }
    return { ...st, bd: Object.keys(bd).length ? bd : undefined, bds: Object.keys(bds).length ? bds : undefined };
  };
  for (let r = rg.r1; r <= r2; r++) for (let c = rg.c1; c <= c2; c++) {
    const k = cellKey(r, c);
    let st: CellStyle = { ...(styles[k] ?? sh.colStyles[c] ?? {}) };
    st = set(st, 't', r === rg.r1 ? edges.t : edges.h);
    st = set(st, 'b', r === r2 ? edges.b : edges.h);
    st = set(st, 'l', c === rg.c1 ? edges.l : edges.v);
    st = set(st, 'r', c === c2 ? edges.r : edges.v);
    if (edges.up !== undefined || edges.down !== undefined) {
      const up = edges.up !== undefined ? edges.up : st.dg?.up ? { color: st.dg.up, style: st.dg.style ?? 'thin' } : null;
      const down = edges.down !== undefined ? edges.down : st.dg?.down ? { color: st.dg.down, style: st.dg.style ?? 'thin' } : null;
      st.dg = up || down ? { up: up?.color, down: down?.color, style: (up ?? down)!.style === 'thin' ? undefined : (up ?? down)!.style } : undefined;
    }
    for (const key of Object.keys(st) as (keyof CellStyle)[]) if (st[key] === undefined) delete st[key];
    if (Object.keys(st).length) styles[k] = st; else delete styles[k];
  }
  return { ...sh, styles };
}
